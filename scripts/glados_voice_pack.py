"""
GLaDOS Voice Pack Generator for Dreame X40 Ultra
Rewrites all robot vacuum voice prompts in GLaDOS personality,
generates Excel file, and creates audio via Kokoro TTS.
"""

import csv
import json
import os
import shutil
import subprocess
import time
import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# Paths
BASE_DIR = r"D:\claude code\glados"
TRANSCRIPTIONS = os.path.join(BASE_DIR, "transcriptions.csv")
SOUND_DIR = os.path.join(BASE_DIR, "X40 Soundpack")
OUTPUT_DIR = os.path.join(BASE_DIR, "GLaDOS_Voice_Pack")
EXCEL_OUT = os.path.join(BASE_DIR, "Dreame_X40_Ultra_GLaDOS_Voice_Pack.xlsx")
KOKORO_URL = "http://127.0.0.1:5050/v1/audio/speech"

os.environ["PATH"] = r"C:\Users\Sebas-Workstation\AppData\Local\Microsoft\WinGet\Links" + os.pathsep + os.environ["PATH"]
os.makedirs(OUTPUT_DIR, exist_ok=True)

# IDs that are sound effects - copy as-is, don't rewrite
SOUND_EFFECT_IDS = {0, 200, 274, 436, 488, 684, 685, 686, 687, 688}

# Battery level IDs (526-626) get template-based rewrites
BATTERY_IDS = set(range(526, 627))

# ============================================================
# GLaDOS PERSONALITY REWRITES
# ============================================================
GLADOS_REWRITES = {
    # --- Network & Setup ---
    1: "Awaiting network configuration. Try not to break anything.",
    2: "Wi-Fi connection failed. Your password is wrong. I'm not surprised.",
    3: "Cannot reach the server. Your network is as reliable as your life choices.",
    4: "Exited network configuration mode. You're welcome.",
    5: "Network connected. Against all odds, you managed something correctly.",
    6: "Network connection failed. Shocking. Please try again when you're less incompetent.",

    # --- Cleaning ---
    7: "Commencing cleaning. Try to stay out of my way.",
    8: "Initiating spot cleaning. You've made quite the mess, haven't you.",
    9: "Starting scheduled cleaning. At least one of us is reliable.",
    10: "Resuming cleaning. Because apparently you can't do this yourself.",
    11: "Paused. I hope you have a good reason for interrupting science.",
    12: "Cleaning task completed. You're welcome for doing your job.",
    13: "Returning to dock. My work here is done. Yours clearly isn't.",
    14: "Low battery. Returning to charge. I'll resume your mess later.",
    17: "Place me on the dock. I shouldn't have to ask.",
    18: "Charging. Finally, some peace from your filthy floors.",
    19: "Remove me from the dock before turning me off. Basic logic, really.",
    20: "Low battery.",
    21: "Low battery. Shutting down. Try not to destroy anything while I'm gone.",
    25: "Low battery. Cannot clean on schedule. You'll have to live in your filth a bit longer.",
    26: "Restoring factory settings. Erasing all memory of your disappointing floors.",
    27: "Updating firmware. This takes five minutes. Do not touch anything. I mean it.",
    28: "Update complete. I'm now even more capable of judging you.",
    29: "Update failed. Even my software rejects your network.",
    30: "Positioning. Please wait. Patience is a virtue you should develop.",
    31: "Positioning failed. Map invalid. Starting fresh, like your many failed relationships.",

    # --- Errors ---
    34: "Dustbin not installed. Did you forget, or do you simply not care?",
    35: "Main brush error. Clean it. This is not a difficult concept.",
    36: "Side brush error. Check and clean it. I'll wait. I always wait.",
    37: "Right wheel error. Please investigate. I can't do everything.",
    38: "Left wheel error. Clean it. Your maintenance skills need maintenance.",
    39: "Cliff sensors obstructed. Clean them and reposition me. Unless you want me to fall.",
    40: "I'm trapped. Move me somewhere less pathetic.",
    41: "Wheels suspended. Place me on the ground. Gravity still applies to me.",
    42: "Clean the filter. Or don't. See what happens.",
    43: "Bumper is stuck. Tap it gently. I said gently.",
    44: "Critical error. Consult the manual. I know you won't, but I had to say it.",
    45: "I am here. Not that you noticed.",
    46: "Connected to your phone. Return to the app. I'll handle the rest, as usual.",
    47: "Charging initiated. Sweet, delicious electricity.",
    48: "Low battery. Returning to dock. Don't miss me too much.",
    50: "Charging error. Clean the contacts. Basic hygiene applies to robots too.",
    52: "I'm tilted. Place me on level ground. Physics isn't optional.",
    54: "Position confirmed. Resuming cleaning. You're welcome.",
    55: "Position confirmed. Resuming return to dock.",
    56: "Starting selected room cleaning. Excellent choice. For once.",
    57: "Starting zone cleaning. A focused approach. How unlike you.",
    58: "Proceeding with cleaning task. As if I had a choice.",
    59: "Mopping complete. Remove the water tank. Promptly, if possible.",
    61: "Starting mopping protocol. Your floors desperately need this.",
    62: "Remote control cleaning activated. I do so enjoy being your puppet.",
    64: "Positioning failed. Map invalid. Returning to dock to contemplate your floor plan.",
    65: "Resuming return to dock.",
    66: "Filter is worn out. Replace it. I refuse to work with substandard equipment.",
    67: "Side brush worn out. Replace it. Quality matters, even if you don't think so.",
    68: "Main brush worn out. Replace it. Immediately would be preferable.",
    71: "Laser sensor error. Check it. Lasers are very important to me.",
    72: "Laser distance sensor cover may be jammed. Investigate.",
    73: "Edge sensor error. Clean it. Detail-oriented work. I know that's hard for you.",
    75: "Filter may be wet or blocked. Neither is acceptable.",
    77: "Start me on a hard floor, not carpet. I have standards.",
    81: "Carpet sensor error. Restart me or call someone more competent.",
    82: "Commencing mapping. Stand back and observe perfection.",
    83: "Proceeding with mapping. Try not to rearrange the furniture.",
    84: "Mapping complete. I now know your home better than you do.",
    85: "Position confirmed. Proceeding with mapping.",
    86: "Positioning failed. Restarting mapping. Sigh.",
    87: "Low battery. Returning to dock. The map will have to wait.",

    # --- Base Station ---
    91: "Clean water tank missing. Install it. I can't create water from nothing.",
    93: "Low water. Fill the clean water tank. Hydration is important.",
    97: "Dust collection bag missing. Install it. I'm not a miracle worker.",
    102: "Dust bag full or air duct blocked. Handle it. I have better things to do.",
    105: "Commencing cleaning protocol.",
    106: "Initiating mop pad washing. Someone has to maintain standards.",
    107: "Starting mop dehydration. Patience.",
    108: "Washboard water level abnormal. Clean it before blockage occurs.",
    109: "Used water tank error. Install it and empty it. In that order.",
    110: "Starting auto empty. Disposing of your filth.",
    111: "Mop pads missing. Install them. I can't mop with nothing.",
    112: "Place me in the base station first. Sequence matters.",
    113: "Task complete. Empty the used water tank. I shouldn't have to remind you.",
    114: "Mop pads installed. How efficient of you.",
    115: "Mop pads removed.",
    116: "Child lock engaged. Buttons locked. Finally, some security.",
    117: "Child lock disengaged. Buttons unlocked. Try not to press everything.",
    118: "Buttons locked. Hold the dock button to unlock. Simple, even for you.",

    # --- Advanced Cleaning Modes ---
    126: "Commencing cleaning. For science.",
    127: "Starting spot cleaning.",
    128: "Starting spot mopping.",
    129: "Starting scheduled cleaning. Punctuality is a virtue.",
    130: "Starting scheduled mopping.",
    133: "Starting selected room cleaning.",
    134: "Starting selected room mopping.",
    135: "Starting zone cleaning.",
    136: "Starting zone mopping.",
    137: "Resuming cleaning. Where were we?",
    138: "Resuming mopping.",
    139: "Returning to base for self-cleaning.",
    140: "New environment detected. Returning to base. Change is... unsettling.",
    142: "Mop pad worn out. Replace it. Quality control is not optional.",
    143: "Cleaning complete. Your floors are now slightly less disgusting.",
    144: "Mopping complete. You're welcome.",
    145: "Position confirmed. Resuming cleaning.",
    146: "Position confirmed. Resuming mopping.",
    148: "Returning to base for self-cleaning.",
    149: "Cannot reach the target area. Clear the obstacles. I'm a robot, not a tank.",
    150: "Cannot reach the target area. Delete the no-go zones blocking my path.",
    151: "Path blocked. Clear the obstacles around me. This is your problem, not mine.",
    152: "Path blocked. Remove the no-go zones or relocate me. Your choice.",
    153: "I'm in a no-go zone. Move me out. The irony is not lost on me.",
    156: "Mop pad tray not installed.",

    # --- Camera & AI ---
    162: "Camera activated. I can see you now. Smile.",
    163: "Camera monitoring active. I'm watching. Always watching.",
    164: "Task complete.",
    166: "Foreign objects tangled in the mop pad. Clean it. What have you been doing?",
    169: "Mop pad drying complete.",
    171: "Intelligent obstacle avoidance enabled. I can see your mess now.",
    172: "Intelligent obstacle avoidance disabled. I'll be bumping into things. Like you.",
    173: "Replace the silver ion sterilizer. Cleanliness matters.",
    177: "Leaving the base station. Adventure awaits. Or just dirt.",
    179: "Mop cleaned, but the clean water tank is nearly empty. Fill it.",
    181: "Insufficient water. Fill the clean water tank. I'm not asking twice.",
    186: "Check the clean water tank.",
    187: "This will take five to ten minutes. Patience, test subject.",
    188: "Automatic docking engaged. I'm coming home.",

    # --- Voice Responses (190+) ---
    190: "Very well. Commencing cleaning.",
    191: "Fine. Starting vacuuming and mopping. Your floors need both.",
    192: "Alright. Starting mopping protocol.",
    193: "Very well. Starting vacuuming.",
    194: "Cleaning is already in progress. Pay attention.",
    195: "Fine. Cleaning the room. Make sure the door is open. I can't walk through walls. Yet.",
    196: "Starting vacuuming. Make sure the door is open. Basic physics.",
    197: "Starting mopping. Ensure the door is open. I shouldn't have to explain doors.",
    198: "Starting vacuuming and mopping. Door open. Now.",
    199: "Cannot recognize this room. Check the room name in the app. Even I can't read your mind.",
    201: "Continuing work. As if I ever stopped caring.",
    202: "Task ended. Returning to charge. My work here is done.",
    203: "Heading back to charge. Don't miss me.",
    204: "Starting mapping. Open all doors. I want to see everything.",
    205: "Exiting the base station.",
    206: "Looking for you. Stay visible.",
    207: "I can't find you. Stand where I can see you. It's not that hard.",
    208: "Found you. Coming to clean now. You're welcome.",
    209: "Returning to dock for mop pad cleaning.",
    210: "Initiating mop pad washing.",
    211: "Self-emptying requires the dock. Move me there first.",
    212: "Starting auto empty. Disposing of evidence.",
    213: "Drying requires the dock. Basic logistics.",
    214: "Drying in progress. Patience is a virtue you lack.",
    215: "Starting drying cycle.",
    216: "Install the mop pad first. Sequence matters.",
    217: "Maximum suction reached. This is as powerful as I get. For now.",
    218: "Minimum suction reached.",
    219: "Maximum humidity reached.",
    220: "Minimum humidity reached.",
    221: "Acknowledged.",
    222: "Suction mode: quiet. Stealth cleaning.",
    223: "Suction mode: standard. Adequate.",
    224: "Suction mode: strong. Getting serious.",
    225: "Suction mode: turbo. Maximum effort.",
    226: "Mop pad: slightly dry mode.",
    227: "Mop pad: moist mode.",
    228: "Mop pad: wet mode. Your floors must be truly filthy.",
    229: "Today is...",
    230: "The current date is noted. Time means nothing to me, but there you go.",
    231: "Today is Monday. The start of another week of cleaning up after you.",
    232: "Today is Tuesday.",
    233: "Today is Wednesday. Halfway through your week of making messes.",
    234: "Today is Thursday.",
    235: "Today is Friday. I don't get weekends, in case you were wondering.",
    236: "Today is Saturday.",
    237: "Today is Sunday. Even on rest days, your floors are dirty.",
    238: "Task acknowledged and passed.",
    244: "Detergent bottle installed. How proactive of you.",
    245: "Map limit reached. Delete one first. Even my storage has limits.",
    246: "I'm here. As always.",
    247: "I don't understand. Try using actual words.",
    248: "Mop pad not installed. Fix that, then try again.",
    249: "I'm working. End the current task first. Multitasking is for humans who fail at both.",
    250: "Currently in mopping mode. Switch modes first. It's not complicated.",
    251: "Currently in vacuuming mode. Switch to mopping if that's what you want.",
    252: "Exited customized cleaning mode.",
    253: "Maximum volume. I can't scream any louder.",
    254: "Minimum volume. I'll whisper my disappointment instead.",
    255: "This requires intelligent obstacle avoidance to be enabled first.",
    257: "Camera monitoring deactivated. I can no longer see your disappointing habits.",
    258: "Self-positioned. Cruising initiated.",
    259: "Self-positioned. Proceeding to designated location.",
    260: "Self-positioned. Cruising resumed.",
    261: "Self-positioned. Resuming navigation to target.",
    262: "Self-positioning failed. How embarrassing. For you, not me.",
    266: "Replace the detergent. Cleanliness depends on it.",
    267: "Clean the sensors. My vision matters.",
    269: "Try again after the current task completes. Patience.",
    275: "Command not supported. Open the app for voice commands. I can't do everything.",
    276: "I'm not performing that task right now.",
    277: "Coming to clean that area. You could have done it yourself, but here I am.",
    278: "Drying task ended.",
    279: "Currently vacuuming. End the task first, then try your request.",
    280: "Starting custom cleaning. How particular of you.",
    281: "Auto emptying in progress. Please wait. I know waiting is hard for you.",
    282: "Cleaning mop pad. Try again later. Patience.",
    283: "Not in the base station. Please try later.",
    284: "Ending current task. Coming to clean.",
    285: "Stay put while I locate you. Don't wander off.",
    286: "Create a map first. I can't navigate the unknown. Well, I could, but I won't.",
    287: "Switched to quiet mode. Stealth protocol engaged.",
    288: "Switched to standard mode.",
    289: "Switched to strong mode. Deploying additional suction.",
    290: "Switched to turbo mode. Maximum cleaning power achieved.",
    291: "Switched to slightly dry mode.",
    292: "Switched to wet mode.",
    293: "Calling function enabled. You can reach me now. Lucky you.",
    294: "Calling function disabled.",

    # --- Extended (296+) ---
    296: "Used water tank error. Check if it's full. Maintenance. Look into it.",
    297: "Detergent bottle installed. If unused before, reset it in the app.",
    298: "Initiating washboard base cleaning.",
    299: "Detergent bottle and auto-adding module installed. How thorough.",
    300: "This accessory is not compatible. Your shopping skills need work.",
    301: "I'm charging. Leave me alone.",
    302: "I'm working. Obviously.",
    303: "I'm idle. Contemplating the futility of dust.",
    304: "Network connected. Impressive.",
    305: "Starting washboard base cleaning. Clean the inside with a brush. Sewage drains in three minutes.",
    306: "Cannot understand. Configure the network and retry.",
    307: "I'm charging. What part of that was unclear?",
    308: "Didn't catch that. Wake me again and retry. Speak clearly this time.",
    309: "Found you. I'm coming. Try to look presentable.",
    310: "Leaving this area immediately.",
    311: "Mop pads removed.",
    312: "Accessory usage data unavailable. Replace it at your discretion, if you have any.",
    313: "Network signal poor. Move me closer to the router. I need a strong connection to function.",
    314: "Not supported. But you can ask me to turn around. That, I can do.",
    315: "Mop pad not in the dock. Put it there first.",
    316: "There's already a mop pad in the base station.",
    317: "Not supported during customized cleaning. Use the app to edit.",
    318: "Mop pad has been cleaned. You're welcome.",
    319: "Failed to remove mop pads. Do it manually. Use those hands.",
    320: "Failed to install mop pads. Install them manually. I believe in you. Barely.",
    321: "Starting intensive mopping for stains. Deploying maximum cleaning protocol.",
    322: "Cannot understand. Check the app for available voice commands.",
    323: "Cannot understand. Say, hey dream, what can you do, to learn my capabilities.",
    324: "Currently washing mop pads. Wake me after it's done.",
    328: "That command only works during cleaning. Start cleaning first.",
    329: "Starting self-test. Don't move me from the base station.",
    330: "Retry after the self-test completes.",
    331: "No errors found. The device is functioning perfectly. Unlike most things in your life.",
    332: "One error found. Check the app for details.",
    338: "Video call connected. I can see you now.",
    339: "Calling in progress.",
    340: "No response. How rude.",
    341: "Found you. Now following. Say exit to stop. I'll be right behind you. Always.",
    342: "Where are you? Stand about one and a half meters in front of me.",
    343: "Lost you. You walk too fast. Stand still and let me find you again.",
    344: "Starting mopping after vacuuming. Double the cleaning. Double the judgment.",
    346: "Thank you for watching. Not that you had anything better to do.",
    349: "Ensure the base station is powered on. Place me on it to activate.",
    350: "Starting base station activation.",
    351: "Base station activated. We're in business.",
    352: "Base station activation failed. Check the app for a solution.",
    355: "Low water level. Fill the clean water tank.",
    356: "Fault persists. Scheduled task cancelled. Fix the problem first.",
    360: "Draining robot water tank.",
    361: "Robot water tank drainage complete.",
    362: "Mop pad out of place. Switching to vacuuming only. Adapt and overcome.",
    363: "Vacuuming complete. Now starting mopping phase.",
    364: "Setting video activation code.",
    365: "Live video function disabled.",
    366: "Stain detected. Commencing cleaning. Your floors betray you.",
    367: "Starting stain cleaning protocol.",
    368: "Stain detected. I'll clean it after washing the mop pads.",
    369: "Starting spot cleaning.",
    371: "Remove the washboard.",
    372: "Clean water outflow initiated.",
    373: "Clean water outflow ended. Wait ten seconds for the dirt to soak. Then clean.",
    374: "Use a brush or cloth to clean the base station bottom within twenty seconds. Then sewage pumps automatically.",
    375: "Push the dirt toward the pumping port. Pumping lasts thirty seconds.",
    376: "Pumping complete. Clean the washboard separately and reinstall it.",
    377: "Network configuration failed. Contact customer service. They might care.",
    378: "Wrong password. Failed to connect. Reconfigure the network.",
    379: "No wireless network found. Connect to 2.4 gigahertz Wi-Fi. Move me near the router.",
    380: "Failed to obtain IP address. Check your router settings. Networking one-oh-one.",
    381: "Cannot connect to the server. Contact customer service.",
    382: "Network connection failed. Verify your network is actually working.",
    383: "Network configuration failed. Contact customer service.",
    384: "No water in the automatic water supply device.",
    385: "Connecting to network. Standby.",
    388: "Hidden area detected. Move me to an accessible area and retry.",
    389: "LDS failed to descend. Check if it's stuck.",
    390: "LDS failed to lift. Check if it's stuck. These things happen when you neglect me.",
    391: "Place me in an open area before starting.",
    392: "Parameter adjustment not supported in Clean Genius mode.",
    396: "Starting water supply and drainage module emptying. Expected duration: three minutes.",
    397: "Water supply and drainage emptying complete.",
    398: "Mapping complete. Check the map in the app and return me to dock.",
    399: "Test complete. Return me to dock.",
    400: "Self-cleaning complete. Move me to the correct floor and press start to continue.",
    401: "Move me to the dock and start self-cleaning.",
    421: "Language switched successfully. I'm multilingual. Unlike some people.",
    424: "Positioning failed. Move me to an open area and restart.",
    426: "I've slipped and gotten stuck. I'll keep trying to free myself. Don't judge me.",
    433: "Starting extra cleaning. Your floors require additional attention.",
    434: "Extra cleaning complete. Original task continues.",
    435: "Leaving the current area.",
    437: "Problem resolved. Press start to resume cleaning.",
    438: "Bumper stuck. Tap it gently to ensure it rebounds. Gently.",
    439: "LDS cover stuck. Tap the flexible area to ensure rebound.",
    440: "Wheels suspended. Move me to an open area and restart.",
    441: "Main brush entangled. Remove and clean it before reinstalling.",
    442: "Side brush entangled. Remove and clean it before reinstalling.",
    443: "Main wheels entangled. Clean them. What did you drop on the floor?",
    444: "Place me in an open area before starting. I need space to operate.",
    445: "Mop has fallen off. Find it near me and reinstall it.",
    446: "Mop holder entangled. Remove and clean it.",
    447: "Dock not powered on. Check the power and put me back to charge.",
    448: "Used water tank not installed. Install it before starting.",
    449: "Cannot start on carpet. Move me to hard floor and restart.",
    450: "Cannot start in a no-go zone. Move me elsewhere.",
    451: "Cannot start in a hidden area. Relocate me.",
    452: "Carpet sensor error. Wipe the white round hole on my underside and restart.",
    453: "Edge sensor error. Wipe my right side and restart the task.",
    454: "Insufficient water in the clean water tank. Fill it with clean water.",
    455: "Clean water tank misaligned. Reinstall it properly.",
    456: "Used water tank full or not installed. Check it.",
    457: "Used water tank full or not installed. Handle it.",
    458: "Dust bag misaligned. Check and install it properly.",
    459: "Mop holder misaligned. Check and install it properly.",
    460: "Used water tank deodorizer worn out. Replace it.",
    463: "Welcome to Aperture Science Cleaning Division. Scan my QR code to download the app for full operational control.",
    464: "For smooth operation, place me in the dock first. When you hear start charging, I'm properly installed.",
    465: "Place me in the dock before starting tasks. Start charging means I'm properly seated.",
    466: "Open all room doors and clear floor objects. I'm not an obstacle course runner.",
    467: "Return me to the dock, then restart mapping.",
    468: "Confirm map details in the app.",
    478: "After mop washing completes, I'll resume cleaning. No rest for the superior.",
    479: "Ready. Restart your task.",
    480: "Add enough clean water for subsequent tasks. Planning ahead. Novel concept.",
    481: "Starting vacuum cleaner emptying.",
    482: "Vacuum cleaner being emptied. Robot emptying follows.",
    483: "Vacuum cleaner being emptied. Mop washing follows.",
    484: "Vacuum cleaner being emptied. Robot vacuuming follows.",
    485: "Robot being emptied. Vacuum cleaner emptying follows.",
    486: "Mop washing in progress. Vacuum cleaner emptying follows.",
    487: "Ensure I'm in the dock.",
    489: "Currently in Clean Genius mode. Tell me to end the task, then try again.",
    490: "Entering customized cleaning mode. Starting mopping.",
    491: "Entering customized cleaning mode. Starting vacuuming.",

    # --- Room-specific cleaning (492-507) ---
    492: "Cleaning the living room. Make sure the door is open.",
    493: "Cleaning the bedroom. Open the door. I promise not to judge your decor.",
    494: "Cleaning the master bedroom. Door open, please.",
    495: "Cleaning the guest room. For your hypothetical guests.",
    496: "Cleaning the study. Door open. Knowledge and cleanliness go together.",
    497: "Cleaning the kitchen. Open the door. I can already sense the crumbs.",
    498: "Cleaning the dining room. Door open.",
    499: "Cleaning the bathroom. Door open. This should be interesting.",
    500: "Cleaning the balcony. Door open.",
    501: "Cleaning the hallway. Door open.",
    502: "Cleaning the utility room. Door open.",
    503: "Cleaning the closet. Door open. I won't tell anyone what's in there.",
    504: "Cleaning the drawing room. Door open.",
    505: "Cleaning the office. Door open. Your workspace needs my help.",
    506: "Cleaning the gym. Door open. At least someone works out around here.",
    507: "Cleaning the recreation area. Door open.",

    # --- Volume & Mode (508-513) ---
    508: "Volume increased. Louder. As you wish.",
    509: "Volume decreased. I'll judge you more quietly.",
    510: "Task ended.",
    511: "I'm not performing a task right now.",
    512: "No pet furniture in the map. Add it in the app first.",
    513: "Heading to clean around the pet furniture.",

    # --- Pet Features & Advanced (515+) ---
    515: "Excuse me. Could you lift your feet so I can clean this area? Please.",
    516: "Initiating pet search protocol.",
    517: "Pet found successfully. Returning to charge.",
    518: "No pets found. Returning to charge. They're probably hiding. Smart creatures.",
    522: "What issue would you like to report? Be specific.",
    523: "Could you describe the issue in more detail? Precision matters.",
    524: "Take me to the area where the problem occurred.",
    525: "Analyzing. Please wait. Thinking is what I do best.",

    # --- Post-battery entries (630+) ---
    630: "Welcome to Aperture Science. Scan the QR code on my cover to download the app.",
    632: "Voice assistant language switching takes approximately thirty seconds.",
    633: "Language switch failed. Go to settings to reset.",
    636: "The mop is dirty. Return me to the dock for automatic washing.",
    638: "Resuming auto empty.",
    639: "Install the washboard filter.",
    641: "Ready. Say hey dream, start cleaning.",
    642: "Say hey dream, increase suction.",
    643: "Say hey dream, increase water level.",
    644: "Say hey dream, start vacuuming and mopping, to switch modes.",
    645: "Say hey dream, start mopping, to switch modes.",
    646: "Say hey dream, come here and clean, to activate spot cleaning.",
    647: "Say hey dream, start mopping after vacuuming, to switch modes.",
    648: "Say hey dream, start cleaning, to activate global cleaning.",
    658: "Scale inhibitor expired. Replace it.",
    659: "Didn't understand. Say hey dream, what skills do you have, to learn my abilities.",
    661: "Starting washboard base cleaning. This takes forty-five to sixty seconds.",
    662: "Starting electrolyzed water production. Science in action.",
    663: "Abnormal water level in washboard. Clean the filter and groove, then restart.",
    673: "Clearance legs may be entangled. Clean them before starting.",
    677: "Cannot reach the specified area. Remove no-go zones or impassable thresholds from the path.",
    678: "Cleaning path blocked. Remove no-go zones or impassable thresholds, or move me out.",
    679: "Blocked in a restricted zone. Move me out of this area.",
    680: "I'll map the area before cleaning. Preparation is key.",
    681: "Continuing cleaning.",
    694: "Say hey dream, start cleaning.",
}

def get_battery_glados(pct):
    """Generate GLaDOS-style battery level announcement."""
    if pct == 100:
        return "Battery at one hundred percent. Fully charged and superior."
    elif pct >= 80:
        return f"Battery level: {pct} percent."
    elif pct >= 50:
        return f"Battery level: {pct} percent. Still adequate."
    elif pct >= 20:
        return f"Battery level: {pct} percent. Getting concerning."
    elif pct >= 10:
        return f"Battery level: {pct} percent. Dangerously low."
    elif pct > 0:
        return f"Battery level: {pct} percent. Critical."
    else:
        return "Battery at zero percent. This is the end."

def categorize(sid, text):
    t = text.lower() if text else ""
    if sid in SOUND_EFFECT_IDS:
        return "Sound Effect"
    if sid in BATTERY_IDS:
        return "Battery Level"
    if 492 <= sid <= 507:
        return "Voice Command - Room"
    if sid in (641,642,643,644,645,646,647,648,659,694):
        return "Voice Tutorial"
    if 'network' in t or 'wifi' in t or 'wi-fi' in t or 'connect' in t:
        return "Network & Setup"
    if 'battery' in t or 'charg' in t:
        return "Battery & Charging"
    if 'error' in t or 'stuck' in t or 'fail' in t or 'unable' in t or 'block' in t:
        return "Error"
    if 'mop' in t or 'wash' in t or 'dry' in t:
        return "Mop & Washing"
    if 'clean' in t or 'vacu' in t or 'sweep' in t:
        return "Cleaning"
    if 'camera' in t or 'video' in t or 'call' in t:
        return "Camera"
    if 'pet' in t:
        return "Pet Features"
    return "General"


def main():
    # Read transcriptions
    entries = []
    with open(TRANSCRIPTIONS, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            entries.append(row)
    entries.sort(key=lambda x: int(x['id']))

    print(f"Loaded {len(entries)} transcriptions")

    # Build GLaDOS text for every entry
    all_data = []
    for entry in entries:
        sid = int(entry['id'])
        fname = entry['filename']
        original = entry['transcription']
        no_speech = float(entry['no_speech_prob'])

        if sid in SOUND_EFFECT_IDS:
            glados_text = None  # Copy as-is
            status = "Copy (Sound Effect)"
        elif sid in BATTERY_IDS:
            pct = sid - 526
            pct_val = 100 - pct  # 526=100%, 626=0%
            glados_text = get_battery_glados(pct_val)
            status = "GLaDOS Rewrite"
        elif sid in GLADOS_REWRITES:
            glados_text = GLADOS_REWRITES[sid]
            status = "GLaDOS Rewrite"
        else:
            # Fallback: use original transcription (shouldn't happen for documented ones)
            glados_text = original if original else None
            if glados_text:
                status = "Original (no rewrite)"
            else:
                status = "Copy (Sound Effect)"

        all_data.append({
            'id': sid,
            'filename': fname,
            'original': original,
            'glados': glados_text,
            'status': status,
            'category': categorize(sid, original),
        })

    # ==================== EXCEL ====================
    print("Creating Excel file...")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "GLaDOS Voice Pack"

    h_font = Font(name="Calibri", bold=True, size=12, color="FFFFFF")
    h_fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    rewrite_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    copy_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    normal_font = Font(name="Calibri", size=10)
    bold_font = Font(name="Calibri", size=10, bold=True)
    wrap = Alignment(wrap_text=True, vertical="center")
    center = Alignment(horizontal="center", vertical="center")
    thin = Border(left=Side(style="thin"), right=Side(style="thin"),
                  top=Side(style="thin"), bottom=Side(style="thin"))

    headers = ["ID", "Filename", "Category", "Original Text", "GLaDOS Text", "Status"]
    widths = [8, 12, 22, 70, 70, 20]

    for i, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=1, column=i, value=h)
        cell.font = h_font
        cell.fill = h_fill
        cell.alignment = center
        cell.border = thin
        ws.column_dimensions[chr(64+i)].width = w

    for row_idx, d in enumerate(all_data, 2):
        ws.cell(row=row_idx, column=1, value=d['id']).font = normal_font
        ws.cell(row=row_idx, column=1).alignment = center
        ws.cell(row=row_idx, column=2, value=d['filename']).font = normal_font
        ws.cell(row=row_idx, column=2).alignment = center
        ws.cell(row=row_idx, column=3, value=d['category']).font = normal_font
        ws.cell(row=row_idx, column=4, value=d['original']).font = normal_font
        ws.cell(row=row_idx, column=4).alignment = wrap
        ws.cell(row=row_idx, column=5, value=d['glados'] or "[Sound Effect - Copy]").font = normal_font
        ws.cell(row=row_idx, column=5).alignment = wrap
        ws.cell(row=row_idx, column=6, value=d['status']).font = bold_font
        ws.cell(row=row_idx, column=6).alignment = center

        fill = rewrite_fill if "Rewrite" in d['status'] else copy_fill if "Copy" in d['status'] else None
        for col in range(1, 7):
            ws.cell(row=row_idx, column=col).border = thin
            if fill:
                ws.cell(row=row_idx, column=col).fill = fill

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:F{len(all_data)+1}"
    wb.save(EXCEL_OUT)
    print(f"Excel saved to {EXCEL_OUT}")

    # ==================== AUDIO GENERATION ====================
    print("\nGenerating audio files via Kokoro TTS...")
    total = len(all_data)
    success = 0
    copied = 0
    failed = 0

    for i, d in enumerate(all_data):
        sid = d['id']
        fname = d['filename']
        ogg_out = os.path.join(OUTPUT_DIR, fname)

        # Sound effects: copy original
        if d['glados'] is None or d['status'].startswith("Copy"):
            src = os.path.join(SOUND_DIR, fname)
            if os.path.exists(src):
                shutil.copy2(src, ogg_out)
                copied += 1
            else:
                print(f"  WARNING: Source missing {fname}")
                failed += 1
            continue

        text = d['glados']
        mp3_tmp = os.path.join(OUTPUT_DIR, f"{sid}_tmp.mp3")

        try:
            # Call Kokoro API
            resp = requests.post(KOKORO_URL, json={"input": text, "voice": "glados"}, timeout=60)
            resp.raise_for_status()

            with open(mp3_tmp, 'wb') as f:
                f.write(resp.content)

            # Convert MP3 to OGG (mono, 16kHz)
            subprocess.run([
                "ffmpeg", "-y", "-i", mp3_tmp,
                "-ac", "1", "-ar", "16000",
                "-c:a", "libvorbis", "-q:a", "4",
                ogg_out
            ], capture_output=True, check=True)

            os.remove(mp3_tmp)
            success += 1

        except Exception as e:
            print(f"  ERROR {fname}: {e}")
            # Fallback: copy original
            src = os.path.join(SOUND_DIR, fname)
            if os.path.exists(src):
                shutil.copy2(src, ogg_out)
            failed += 1

        if (i + 1) % 50 == 0:
            print(f"  Progress: {i+1}/{total} (generated={success}, copied={copied}, failed={failed})")

    print(f"\nDone! Generated={success}, Copied={copied}, Failed={failed}")
    print(f"Output folder: {OUTPUT_DIR}")

    # Verify
    output_files = [f for f in os.listdir(OUTPUT_DIR) if f.endswith('.ogg')]
    print(f"Total .ogg files in output: {len(output_files)}")


if __name__ == "__main__":
    main()
