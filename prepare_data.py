"""Step 3: prepare My Movie Shelf data and produce a reconciliation report.

Save beside main.py. Requires: python -m pip install openpyxl
Run: python prepare_data.py
Source workbooks are opened for reading only. Excel macros are never executed.
Outputs are generated in data/processed/step3. Re-running replaces those outputs.
Includes 127 user-approved matches and 91 James-confirmed owned title groups.
Unapproved rows are reported. Ownership does not establish watch status or copy count.
"""

from collections import Counter, defaultdict
from datetime import date, datetime
from difflib import SequenceMatcher
from pathlib import Path
import csv
import hashlib
import json
import math
import re
import warnings

import openpyxl


PROJECT_FOLDER = Path(__file__).resolve().parent
ORIGINAL = PROJECT_FOLDER / "data" / "original"
OUTPUT = PROJECT_FOLDER / "data" / "processed" / "step3"
MAIN_FILE = "Complete Horror Movie List.xlsx"
PICKER_FILE = "Horror Movie Picker.xlsm"

# These corrections and status colors were reviewed during our walkthrough.
DATE_CORRECTIONS = {
    "July1986": "July/1986", "Ocr/2011": "Oct/2011", "Sep2012": "Sep/2012"
}
DATE_TITLES = {
    (2011, 11, 11): "11-11-11", (2012, 12, 12): "12-12-12"
}
TV_TITLES = {
    "storm of the century", "the haunting of bly manor",
    "the haunting of hill house", "11.22.63", "rose red",
    "stephen king's the shining", "damien: the series", "dexter: new blood",
    "friday the 13th: the series", "friday the 13th: the series 3",
    "nightmares & dreamscapes", "the outsider", "the stand", "the twilight zone"
}


# Decisions confirmed by Mariah and James. Identify titles by name/year, not CSV order.
APPROVED_DECISIONS = [{'source_title': 'Alien3', 'source_year': 1992, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B61'], 'decision': 'match', 'target_title': 'Alien 3', 'target_year': 1992},
    {'source_title': 'Alien: Covenant', 'source_year': 2017, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B63'], 'decision': 'match', 'target_title': 'Alien Covenant', 'target_year': 2017},
    {'source_title': 'Amityville 4: The Evil Escapes', 'source_year': 1989, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B96'], 'decision': 'match', 'target_title': 'The Amityville Horror 4: The Evil Escapes', 'target_year': 1989},
    {'source_title': 'Amityville Horror, My', 'source_year': 2012, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B106'], 'decision': 'match', 'target_title': 'My Amityville Horror', 'target_year': 2012},
    {'source_title': 'A Nightmare on Elm Street 6: Final Nightmare', 'source_year': 1991, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B124'], 'decision': 'match', 'target_title': "Freddy's Dead: The Final Nightmare", 'target_year': 1991},
    {'source_title': 'A Nightmare on Elm Street 7: New Nightmare', 'source_year': 1994, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B125'], 'decision': 'match', 'target_title': 'New Nightmare', 'target_year': 1994},
    {'source_title': 'A Nightmare on Elm Street 8: Freddy vs Jason', 'source_year': 2003, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B126'], 'decision': 'match', 'target_title': 'Freddy vs. Jason', 'target_year': 2003},
    {'source_title': 'Ash vs Evil Dead Season 1', 'source_year': 2015, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B154'], 'decision': 'match', 'target_title': 'Ash vs Evil Dead: Season 1', 'target_year': 2015},
    {'source_title': 'Ash vs Evil Dead Season 2', 'source_year': 2016, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B155'], 'decision': 'match', 'target_title': 'Ash vs Evil Dead: Season 2', 'target_year': 2016},
    {'source_title': 'Ash vs Evil Dead Season 3', 'source_year': 2018, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B156'], 'decision': 'match', 'target_title': 'Ash vs Evil Dead: Season 3', 'target_year': 2018},
    {'source_title': 'Blob 2: Son of the Blob', 'source_year': 1972, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B247'], 'decision': 'match', 'target_title': 'Beware! The Blob', 'target_year': 1972},
    {'source_title': 'BOO', 'source_year': 2018, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B267'], 'decision': 'match', 'target_title': 'Boo!', 'target_year': 2018},
    {'source_title': 'Boogeyman', 'source_year': 1980, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B269'], 'decision': 'match', 'target_title': 'The Boogey Man', 'target_year': 1980},
    {'source_title': 'Boogeyman, Return of the', 'source_year': 1994, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B270'], 'decision': 'match', 'target_title': 'Return of the Boogeyman', 'target_year': 1994},
    {'source_title': 'Brams: The Boy 2', 'source_year': 2020, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B277'], 'decision': 'match', 'target_title': 'Brams: The Boy II', 'target_year': 2020},
    {'source_title': 'Candyman 2: Farewell to the Flesh', 'source_year': 1995, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B311'], 'decision': 'match', 'target_title': 'Candyman: Farewell to the Flesh', 'target_year': 1995},
    {'source_title': 'Candyman 3: Day of the dead', 'source_year': 1999, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B312'], 'decision': 'match', 'target_title': 'Candyman: Day of the Dead', 'target_year': 1999},
    {'source_title': 'Cat People: The Curse of The', 'source_year': 1944, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B332'], 'decision': 'match', 'target_title': 'The Curse of the Cat People', 'target_year': 1944},
    {'source_title': 'Children of the Corn 2: The Final Sacrifice', 'source_year': 1992, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B353'], 'decision': 'match', 'target_title': 'Children of the Corn II: The Final Sacrifice', 'target_year': 1992},
    {'source_title': 'Children of the Corn 3: Urban Harvest', 'source_year': 1995, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B354'], 'decision': 'match', 'target_title': 'Children of the Corn III: Urban Harvest', 'target_year': 1995},
    {'source_title': 'Children of the Corn 4: The Gathering', 'source_year': 1996, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B355'], 'decision': 'match', 'target_title': 'Children of the Corn: The Gathering', 'target_year': 1996},
    {'source_title': 'Children of the Corn 5: Fields of Terror', 'source_year': 1998, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B356'], 'decision': 'match', 'target_title': 'Children of the Corn V: Fields of Terror', 'target_year': 1998},
    {'source_title': 'Children of the Corn 7: Revelation', 'source_year': 2001, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B358'], 'decision': 'match', 'target_title': 'Children of the Corn: Revelation', 'target_year': 2001},
    {'source_title': 'Children of the Corn 10: Runaway', 'source_year': 2018, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B359'], 'decision': 'match', 'target_title': 'Children of the Corn: Runaway', 'target_year': 2018},
    {'source_title': "Child's Play 3", 'source_year': 1991, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B364'], 'decision': 'match', 'target_title': 'Childs Play 3', 'target_year': 1991},
    {'source_title': "Child's Play (2019)", 'source_year': 2019, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B365'], 'decision': 'match', 'target_title': 'Childs Play', 'target_year': 2019},
    {'source_title': 'C.H.U.D. 2: Bud the C.H.U.D.', 'source_year': 1989, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B371'], 'decision': 'match', 'target_title': 'C.H.U.D. II: Bud the C.H.U.D.', 'target_year': 1989},
    {'source_title': 'Chucky, Bride of', 'source_year': 1998, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B375'], 'decision': 'match', 'target_title': 'Bride of Chucky', 'target_year': 1998},
    {'source_title': 'Chucky, Seed of', 'source_year': 2004, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B376'], 'decision': 'match', 'target_title': 'Seed of Chucky', 'target_year': 2004},
    {'source_title': 'Chucky, Curse of', 'source_year': 2013, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B377'], 'decision': 'match', 'target_title': 'Curse of Chucky', 'target_year': 2013},
    {'source_title': 'Chucky, Cult of', 'source_year': 2017, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B378'], 'decision': 'match', 'target_title': 'Cult of Chucky', 'target_year': 2017},
    {'source_title': 'Craft: Legacy, The', 'source_year': 2020, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B427'], 'decision': 'match', 'target_title': 'Craft: Legacy', 'target_year': 2020},
    {'source_title': 'Creature, Revenge of the', 'source_year': 1955, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B435'], 'decision': 'match', 'target_title': 'Revenge of the Creature', 'target_year': 1955},
    {'source_title': 'Creepy Crawlers (They Nest)', 'source_year': 2000, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B443'], 'decision': 'match', 'target_title': 'Creepy Crawlers', 'target_year': 2000},
    {'source_title': 'Daybreakers', 'source_year': 2009, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B500', 'Complete Horror Movie List.xlsx|Year|B993', 'Complete Horror Movie List.xlsx|Runtime|B639', 'Complete Horror Movie List.xlsx|IMDB|B463', 'Complete Horror Movie List.xlsx|Rotten Tomatoes|B643'], 'decision': 'add_owned'},
    {'source_title': 'Dead Alive (AKA Braindead)', 'source_year': 1992, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B502'], 'decision': 'match', 'target_title': 'Dead Alive', 'target_year': 1992},
    {'source_title': 'Dracula, Son of', 'source_year': 1943, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B611'], 'decision': 'match', 'target_title': 'Son of Dracula', 'target_year': 1943},
    {'source_title': 'Dracula, House of', 'source_year': 1945, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B612'], 'decision': 'match', 'target_title': 'House of Dracula', 'target_year': 1945},
    {'source_title': 'Dracula, Horror of', 'source_year': 1958, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B613'], 'decision': 'match', 'target_title': 'Horror of Dracula', 'target_year': 1958},
    {'source_title': 'Dracula, Taste the Blood of', 'source_year': 1970, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B614'], 'decision': 'match', 'target_title': 'Taste the Blood of Dracula', 'target_year': 1970},
    {'source_title': "Dracula, Bram Stoker's", 'source_year': 1992, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B616'], 'decision': 'match', 'target_title': "Bram Stoker's Dracula", 'target_year': 1992},
    {'source_title': 'Final Destination 4, The', 'source_year': 2009, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B722'], 'decision': 'match', 'target_title': 'The Final Destination', 'target_year': 2009},
    {'source_title': 'Final Prayer (The Borderlands)', 'source_year': 2013, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B727'], 'decision': 'match', 'target_title': 'Final Prayer', 'target_year': 2013},
    {'source_title': 'Fly 2, The', 'source_year': 1989, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B737'], 'decision': 'match', 'target_title': 'The Fly II', 'target_year': 1989},
    {'source_title': 'Frankenstein, Bride of', 'source_year': 1935, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B749'], 'decision': 'match', 'target_title': 'Bride of Frankenstein', 'target_year': 1935},
    {'source_title': 'Frankenstein, Son of', 'source_year': 1939, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B750'], 'decision': 'match', 'target_title': 'Son of Frankenstein', 'target_year': 1939},
    {'source_title': 'Frankenstein, The Ghost of', 'source_year': 1942, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B751'], 'decision': 'match', 'target_title': 'The Ghost of Frankenstein', 'target_year': 1942},
    {'source_title': 'Frankenstein, House of', 'source_year': 1944, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B753'], 'decision': 'match', 'target_title': 'House of Frankenstein', 'target_year': 1944},
    {'source_title': 'Frankenstein, The Curse of', 'source_year': 1957, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B754'], 'decision': 'match', 'target_title': 'The Curse of Frankenstein', 'target_year': 1957},
    {'source_title': "Frankenstein: Mary Shelley's", 'source_year': 1994, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B755'], 'decision': 'match', 'target_title': "Mary Shelley's Frankenstein", 'target_year': 1994},
    {'source_title': 'Friday the 13th Part III', 'source_year': 1982, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B763'], 'decision': 'match', 'target_title': 'Friday the 13th: Part III', 'target_year': 1982},
    {'source_title': 'Jason Goes to Hell', 'source_year': 1993, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B769'], 'decision': 'match', 'target_title': 'Jason Goes to Hell: The Final Friday', 'target_year': 1993},
    {'source_title': 'Friday the 13th: The Series 2', 'source_year': 1988, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B773'], 'decision': 'match', 'target_title': 'Friday the 13th The Series: Season 2', 'target_year': 1988},
    {'source_title': 'Ghostbusters 2', 'source_year': 1989, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B812'], 'decision': 'match', 'target_title': 'Ghostbusters II', 'target_year': 1989},
    {'source_title': 'Gingerdead Man 3', 'source_year': 2011, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B827'], 'decision': 'match', 'target_title': 'Gingerdead Man 3: Saturday Night Clever', 'target_year': 2011},
    {'source_title': 'Godzilla, Shin', 'source_year': 2016, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B836'], 'decision': 'match', 'target_title': 'Shin Godzilla', 'target_year': 2016},
    {'source_title': 'Going to Pieces', 'source_year': 2006, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B841'], 'decision': 'match', 'target_title': 'Going to Pieces: The Rise and Fall of the Slasher Film', 'target_year': 2006},
    {'source_title': 'Hachet 4: Victor Crowley', 'source_year': 2017, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B888'], 'decision': 'match', 'target_title': 'Victor Crowley', 'target_year': 2017},
    {'source_title': 'Halloween 6: Curse of Michael Myers', 'source_year': 1995, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B898'], 'decision': 'match', 'target_title': 'Halloween: The Curse of Michael Myers', 'target_year': 1995},
    {'source_title': 'Halloween 7: H2O', 'source_year': 1998, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B899'], 'decision': 'match', 'target_title': 'Halloween H20', 'target_year': 1998},
    {'source_title': 'Halloween 8: Resurrection', 'source_year': 2002, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B900'], 'decision': 'match', 'target_title': 'Halloween: Resurrection', 'target_year': 2002},
    {'source_title': 'Halloween 2', 'source_year': 2009, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B902'], 'decision': 'match', 'target_title': 'Halloween II', 'target_year': 2009},
    {'source_title': 'Hellraiser 4: Bloodline', 'source_year': 1996, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B957'], 'decision': 'match', 'target_title': 'Hellraiser: Bloodline', 'target_year': 1996},
    {'source_title': 'Hellraiser 5: Inferno', 'source_year': 2000, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B958'], 'decision': 'match', 'target_title': 'Hellraiser: Inferno', 'target_year': 2000},
    {'source_title': 'Hellraiser Judgement', 'source_year': 2018, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B963'], 'decision': 'match', 'target_title': 'Hellraiser: Judgement', 'target_year': 2018},
    {'source_title': 'His Name Was Jason', 'source_year': 2009, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B981'], 'decision': 'match', 'target_title': 'His Name Was Jason: 30 Years of Friday the 13th', 'target_year': 2009},
    {'source_title': 'House on Haunted Hill, Return to', 'source_year': 2007, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1024'], 'decision': 'match', 'target_title': 'Return to House on Haunted Hill', 'target_year': 2007},
    {'source_title': 'I Spit on Your Grave 3', 'source_year': 2015, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1115'], 'decision': 'match', 'target_title': 'I Spit on Your Grave 3: Vengence is Mine', 'target_year': 2015},
    {'source_title': 'Kill Theory', 'source_year': 2008, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1172'], 'decision': 'match', 'target_title': 'Kill Theory', 'target_year': 2009},
    {'source_title': 'Leprechaun 5: In the Hood', 'source_year': 2000, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1224'], 'decision': 'match', 'target_title': 'Leprechaun In the Hood', 'target_year': 2000},
    {'source_title': 'Leprechaun 6: Goes Back to the Hood', 'source_year': 2003, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1225'], 'decision': 'match', 'target_title': 'Leprechaun Goes Back to the Hood', 'target_year': 2003},
    {'source_title': 'Leprechaun 7: Origins', 'source_year': 2014, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1226'], 'decision': 'match', 'target_title': 'Leprechaun Origins', 'target_year': 2014},
    {'source_title': 'Leprechaun 8: Returns', 'source_year': 2018, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1227'], 'decision': 'match', 'target_title': 'Leprechaun Returns', 'target_year': 2018},
    {'source_title': 'Lost After Dark', 'source_year': 2014, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1252'], 'decision': 'match', 'target_title': 'Lost After Dark', 'target_year': 2015},
    {'source_title': 'Messengers', 'source_year': 2007, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1298'], 'decision': 'match', 'target_title': 'The Messengers', 'target_year': 2007},
    {'source_title': 'Mother', 'source_year': 2017, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1331'], 'decision': 'match', 'target_title': 'Mother!', 'target_year': 2017},
    {'source_title': 'Omen 2: Damien', 'source_year': 1978, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1423'], 'decision': 'match', 'target_title': 'Damien: Omen II', 'target_year': 1978},
    {'source_title': 'Omen 4: The Awakening', 'source_year': 1991, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1425'], 'decision': 'match', 'target_title': 'Omen IV: The Awakening', 'target_year': 1991},
    {'source_title': 'Omen, The First', 'source_year': 2024, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1427'], 'decision': 'match', 'target_title': 'The First Omen', 'target_year': 2024},
    {'source_title': 'Pact 2, The', 'source_year': 2014, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1456'], 'decision': 'match', 'target_title': 'The Pact II', 'target_year': 2014},
    {'source_title': 'Paranomal Activity 5: The Marked Ones', 'source_year': 2014, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1464'], 'decision': 'match', 'target_title': 'Paranomal Activity: The Marked Ones', 'target_year': 2014},
    {'source_title': 'Paranomal Activity 6: The Ghost Dimension', 'source_year': 2015, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1465'], 'decision': 'match', 'target_title': 'Paranomal Activity: The Ghost Dimension', 'target_year': 2015},
    {'source_title': 'Phantasm 3: Lord of the Dead', 'source_year': 1994, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1486'], 'decision': 'match', 'target_title': 'Phantasm III: Lord of the Dead', 'target_year': 1994},
    {'source_title': 'Phantasm 4: Oblivion', 'source_year': 1998, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1487'], 'decision': 'match', 'target_title': 'Phantasm IV: Oblivion', 'target_year': 1998},
    {'source_title': 'Phantasm 5: Rager', 'source_year': 2016, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1488'], 'decision': 'match', 'target_title': 'Phantasm V: Rager', 'target_year': 2016},
    {'source_title': 'Prophecy', 'source_year': 1995, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1548'], 'decision': 'match', 'target_title': 'The Prophecy', 'target_year': 1995},
    {'source_title': 'Prophecy 2', 'source_year': 1998, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1549'], 'decision': 'match', 'target_title': 'The Prophecy II', 'target_year': 1998},
    {'source_title': 'Prophecy 3: The Ascent', 'source_year': 2000, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1550'], 'decision': 'match', 'target_title': 'The Prophecy 3: The Ascent', 'target_year': 2000},
    {'source_title': 'Prophecy 4: The Uprising', 'source_year': 2005, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1551'], 'decision': 'match', 'target_title': 'The Prophecy: The Uprising', 'target_year': 2005},
    {'source_title': 'Prophecy 5: Forsaken', 'source_year': 2005, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1552', 'Complete Horror Movie List.xlsx|Year|B760', 'Complete Horror Movie List.xlsx|Runtime|B1588', 'Complete Horror Movie List.xlsx|IMDB|B1268', 'Complete Horror Movie List.xlsx|Rotten Tomatoes|B1407'], 'decision': 'match', 'target_title': 'The Prophecy 5: Forsaken', 'target_year': 2005},
    {'source_title': 'Pumpkinhead 3: Ashes to Ashes', 'source_year': 2006, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1565'], 'decision': 'match', 'target_title': 'Pumpkinhead: Ashes to Ashes', 'target_year': 2006},
    {'source_title': 'Puppet Master 6: Curse of the', 'source_year': 1998, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1572'], 'decision': 'match', 'target_title': 'Curse of the Puppet Master', 'target_year': 1998},
    {'source_title': 'Puppet Master 7: Retro', 'source_year': 1999, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1573'], 'decision': 'match', 'target_title': 'Retro Puppet Master', 'target_year': 1999},
    {'source_title': 'Puppet Master 8: The Legacy', 'source_year': 2003, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1574'], 'decision': 'match', 'target_title': 'Puppet Master: The Legacy', 'target_year': 2003},
    {'source_title': 'Puppet Master 9: Axis of Evil', 'source_year': 2010, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1575'], 'decision': 'match', 'target_title': 'Puppet Master: Axis of Evil', 'target_year': 2010},
    {'source_title': 'Puppet Master 12: The Littlest Reich', 'source_year': 2018, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1576'], 'decision': 'match', 'target_title': 'Puppet Master: The Littlest Reich', 'target_year': 2018},
    {'source_title': 'Puppet Master 13: Blade: The Iron Cross', 'source_year': 2020, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1577'], 'decision': 'match', 'target_title': 'Blade: The Iron Cross', 'target_year': 2020},
    {'source_title': 'Purge: The First', 'source_year': 2018, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1581'], 'decision': 'match', 'target_title': 'The First Purge', 'target_year': 2018},
    {'source_title': 'Purge, The Forever', 'source_year': 2021, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1582'], 'decision': 'match', 'target_title': 'The Forever Purge', 'target_year': 2021},
    {'source_title': 'Re-Animator 2: Bride of', 'source_year': 1990, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1605'], 'decision': 'match', 'target_title': 'Bride of Re-Animator', 'target_year': 1990},
    {'source_title': 'Re-Animator 3: Beyond', 'source_year': 2003, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1606'], 'decision': 'match', 'target_title': 'Beyond Re-Animator', 'target_year': 2003},
    {'source_title': 'Ring Vs Grudge', 'source_year': 2016, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1647'], 'decision': 'match', 'target_title': 'Sadako vs. Kayako', 'target_year': 2016},
    {'source_title': "Salem's Lot, A Return to", 'source_year': 1987, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1667'], 'decision': 'match', 'target_title': "A Return to Salem's Lot", 'target_year': 1987},
    {'source_title': 'Saw 8: Jigsaw', 'source_year': 2017, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1682'], 'decision': 'match', 'target_title': 'Jigsaw', 'target_year': 2017},
    {'source_title': 'Scary Movie 5', 'source_year': 2013, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1694'], 'decision': 'match', 'target_title': 'Scary Movie V', 'target_year': 2013},
    {'source_title': 'Scream: The Series', 'source_year': 2015, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1707'], 'decision': 'match', 'target_title': 'Scream: The Series Season 1', 'target_year': 2015},
    {'source_title': 'Shining, The (1997)', 'source_year': 1997, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1736'], 'decision': 'match', 'target_title': "Stephen King's The Shining", 'target_year': 1997},
    {'source_title': 'Sleepaway Camp IV, Return to', 'source_year': 2008, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1785'], 'decision': 'match', 'target_title': 'Return to Sleepaway Camp', 'target_year': 2008},
    {'source_title': 'Stylist, The', 'source_year': 2020, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1861'], 'decision': 'match', 'target_title': 'The Sylist', 'target_year': 2020},
    {'source_title': 'Tommyknockers', 'source_year': 1993, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1942'], 'decision': 'match', 'target_title': 'The Tommyknockers', 'target_year': 1993},
    {'source_title': 'Tremors 5: Bloodlines', 'source_year': 2015, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1963'], 'decision': 'match', 'target_title': 'Tremors: Bloodlines', 'target_year': 2015},
    {'source_title': 'Tremors 6: A Cold Day in Hell', 'source_year': 2018, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1964'], 'decision': 'match', 'target_title': 'Tremors: A Cold Day in Hell', 'target_year': 2018},
    {'source_title': 'Tremors 7: Shrieker Island', 'source_year': 2020, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1965'], 'decision': 'match', 'target_title': 'Tremors: Shrieker Island', 'target_year': 2020},
    {'source_title': 'Twilight Zone: Season 1 (2019), The', 'source_year': 2019, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B1992'], 'decision': 'match', 'target_title': 'The Twilight Zone', 'target_year': 2019, 'season_number': 1},
    {'source_title': 'Uninvited, The (A Tale of Two Sisters Remake)', 'source_year': 2009, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B2012'], 'decision': 'match', 'target_title': 'The Uninvited', 'target_year': 2009},
    {'source_title': 'Village of the Damned 2: Children of the Damned', 'source_year': 1964, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B2055'], 'decision': 'match', 'target_title': 'Children of the Damned', 'target_year': 1964},
    {'source_title': 'Voices (Someone Behind You)', 'source_year': 2007, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B2064'], 'decision': 'match', 'target_title': 'Voices', 'target_year': 2007},
    {'source_title': 'Willard 2: Ben', 'source_year': 1972, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B2119'], 'decision': 'match', 'target_title': 'Ben', 'target_year': 1972},
    {'source_title': 'VVitch, The', 'source_year': 2015, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B2131'], 'decision': 'match', 'target_title': 'The Witch', 'target_year': 2015},
    {'source_title': 'Wolf of London, She-', 'source_year': 1946, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B2149'], 'decision': 'match', 'target_title': 'She-Wolf of London', 'target_year': 1946},
    {'source_title': 'Zombie Diaries 2: World of the Dead, The', 'source_year': 2011, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|B2177'], 'decision': 'match', 'target_title': 'Zombie Diaries 2: World of the Dead', 'target_year': 2011},
    {'source_title': 'Skeleton Crew', 'source_year': 2009, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I4'], 'decision': 'add_owned'},
    {'source_title': 'Underworld', 'source_year': 2003, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I5'], 'decision': 'add_owned'},
    {'source_title': 'Underworld: Evolution', 'source_year': 2006, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I6'], 'decision': 'add_owned'},
    {'source_title': 'Underworld: Rise of the Lycans', 'source_year': 2009, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I7'], 'decision': 'add_owned'},
    {'source_title': 'Underworld: Awakening', 'source_year': 2012, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I8'], 'decision': 'add_owned'},
    {'source_title': 'Underworld: Blood Wars', 'source_year': 2016, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I9'], 'decision': 'add_owned'},
    {'source_title': 'Freaked', 'source_year': 1993, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I10'], 'decision': 'add_owned'},
    {'source_title': 'Black Roses', 'source_year': 1988, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I11'], 'decision': 'add_owned'},
    {'source_title': 'Madhouse', 'source_year': 1981, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I12'], 'decision': 'add_owned'},
    {'source_title': 'Funny Man', 'source_year': 1994, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I13'], 'decision': 'add_owned'},
    {'source_title': 'Mardi Gras Massacre', 'source_year': 1978, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I14'], 'decision': 'add_owned'},
    {'source_title': 'Rattlers', 'source_year': 1976, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I15'], 'decision': 'add_owned'},
    {'source_title': 'The Atticus Institute', 'source_year': 2015, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I16'], 'decision': 'add_owned'},
    {'source_title': 'Stung', 'source_year': 2015, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I17'], 'decision': 'add_owned'},
    {'source_title': 'Island of Lost Souls', 'source_year': 1932, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I18'], 'decision': 'add_owned'},
    {'source_title': 'Scarecrow', 'source_year': 2002, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I19'], 'decision': 'add_owned'},
    {'source_title': 'Scarecrow Slayer', 'source_year': 2003, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I20'], 'decision': 'add_owned'},
    {'source_title': 'The Wizard of Gore', 'source_year': 1970, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I21'], 'decision': 'add_owned'},
    {'source_title': 'The Gore Gore Girls', 'source_year': 1972, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I22'], 'decision': 'add_owned'},
    {'source_title': 'Coming Home in the Dark', 'source_year': 2021, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I23'], 'decision': 'add_owned'},
    {'source_title': 'Shock', 'source_year': 1977, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I24'], 'decision': 'add_owned'},
    {'source_title': 'Mom', 'source_year': 1990, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I25'], 'decision': 'add_owned'},
    {'source_title': 'Pennywise: The Story of It', 'source_year': 2021, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I26'], 'decision': 'add_owned'},
    {'source_title': 'The Brain', 'source_year': 1988, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I27'], 'decision': 'add_owned'},
    {'source_title': 'Splice', 'source_year': 2009, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I28'], 'decision': 'add_owned'},
    {'source_title': 'Delirium', 'source_year': 1987, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I29'], 'decision': 'add_owned'},
    {'source_title': 'Ants', 'source_year': 1977, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I30'], 'decision': 'add_owned'},
    {'source_title': 'Cheap Thrills', 'source_year': 2013, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I31'], 'decision': 'add_owned'},
    {'source_title': 'Pinocchio 964', 'source_year': 1991, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I32'], 'decision': 'add_owned'},
    {'source_title': 'Jigoku', 'source_year': 1960, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I33'], 'decision': 'add_owned'},
    {'source_title': 'Exit 8', 'source_year': 2025, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I34'], 'decision': 'add_owned'},
    {'source_title': 'Vamps', 'source_year': 2012, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I35'], 'decision': 'add_owned'},
    {'source_title': 'Snuff', 'source_year': 1976, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I36'], 'decision': 'add_owned'},
    {'source_title': 'The Bunny Game', 'source_year': 2011, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I37'], 'decision': 'add_owned'},
    {'source_title': 'Blood Diner', 'source_year': 1987, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I38'], 'decision': 'add_owned'},
    {'source_title': 'Parents', 'source_year': 1988, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I39'], 'decision': 'add_owned'},
    {'source_title': 'Earth Girls Are Easy', 'source_year': 1988, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I40'], 'decision': 'add_owned'},
    {'source_title': 'Boy Eats Girl', 'source_year': 2005, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I41'], 'decision': 'add_owned'},
    {'source_title': 'Sundown: The Vampire in Retreat', 'source_year': 1989, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I42'], 'decision': 'add_owned'},
    {'source_title': 'Love at First Bite', 'source_year': 1979, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I43'], 'decision': 'add_owned'},
    {'source_title': 'A Blade in the Dark', 'source_year': 1983, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I44'], 'decision': 'add_owned'},
    {'source_title': 'Macabre', 'source_year': 1980, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I45'], 'decision': 'add_owned'},
    {'source_title': 'Night School', 'source_year': 1981, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I46'], 'decision': 'add_owned'},
    {'source_title': 'Student Bodies', 'source_year': 1981, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I47'], 'decision': 'add_owned'},
    {'source_title': 'Kids Vs. Aliens', 'source_year': 2022, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I48'], 'decision': 'add_owned'},
    {'source_title': 'HeBGB TV', 'source_year': 2022, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I49'], 'decision': 'add_owned'},
    {'source_title': 'Earth Vs. The Spider', 'source_year': 2001, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I50'], 'decision': 'add_owned'},
    {'source_title': 'The Spider', 'source_year': 1958, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I51'], 'decision': 'add_owned'},
    {'source_title': 'Tokyo Gore Police', 'source_year': 2008, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I52'], 'decision': 'add_owned'},
    {'source_title': 'Fat Girl', 'source_year': 2001, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I53'], 'decision': 'add_owned'},
    {'source_title': 'Satanic Hispanics', 'source_year': 2022, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I54'], 'decision': 'add_owned'},
    {'source_title': 'Madman', 'source_year': 1981, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I55'], 'decision': 'add_owned'},
    {'source_title': 'Hokum', 'source_year': 2026, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I56'], 'decision': 'add_owned'},
    {'source_title': 'Siege', 'source_year': 1983, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I57'], 'decision': 'add_owned'},
    {'source_title': 'Monsters Inc.', 'source_year': 2001, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I58'], 'decision': 'add_owned'},
    {'source_title': 'Mickey Mouse House of Villians', 'source_year': 2002, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I59'], 'decision': 'add_owned'},
    {'source_title': 'Madhouse', 'source_year': 1974, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I60'], 'decision': 'add_owned'},
    {'source_title': 'Cult', 'source_year': 2013, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I71'], 'decision': 'add_owned'},
    {'source_title': 'Occult', 'source_year': 2009, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I72'], 'decision': 'add_owned'},
    {'source_title': 'The Case of the Bloody Iris', 'source_year': 1972, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I85'], 'decision': 'add_owned'},
    {'source_title': 'Death Laid an Egg', 'source_year': 1968, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I86'], 'decision': 'add_owned'},
    {'source_title': 'The Killer Must Kill Again', 'source_year': 1975, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I87'], 'decision': 'add_owned'},
    {'source_title': 'Your Vice Is a Locked Room and Only I Have the Key', 'source_year': 1972, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I88'], 'decision': 'add_owned'},
    {'source_title': 'The Color Out of Space', 'source_year': 2010, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I107'], 'decision': 'add_owned'},
    {'source_title': 'Evidence', 'source_year': 2011, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I121'], 'decision': 'add_owned'},
    {'source_title': 'Night Shot', 'source_year': 2018, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I122'], 'decision': 'add_owned'},
    {'source_title': 'Chime', 'source_year': 2024, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I129'], 'decision': 'add_owned'},
    {'source_title': 'The Burning Moon', 'source_year': 1992, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I134'], 'decision': 'add_owned'},
    {'source_title': 'Premutos: The Fallen Angel', 'source_year': 1997, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I135'], 'decision': 'add_owned'},
    {'source_title': 'Scream', 'source_year': 1981, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I175'], 'decision': 'add_owned'},
    {'source_title': 'Mirror Mirror', 'source_year': 1990, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I181'], 'decision': 'add_owned'},
    {'source_title': 'Contamination', 'source_year': 1980, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I186'], 'decision': 'add_owned'},
    {'source_title': 'Night Life', 'source_year': 1989, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I189'], 'decision': 'add_owned'},
    {'source_title': 'The Last Horror Film', 'source_year': 1982, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I190'], 'decision': 'add_owned'},
    {'source_title': 'Rush Week', 'source_year': 1989, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I195'], 'decision': 'add_owned'},
    {'source_title': 'Night of the Scarecrow', 'source_year': 1995, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I204'], 'decision': 'add_owned'},
    {'source_title': 'Night of the Zombies (AKA Virus)', 'source_year': 1980, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I210'], 'decision': 'add_owned'},
    {'source_title': 'Boo', 'source_year': 2005, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I213'], 'decision': 'add_owned'},
    {'source_title': 'Cut', 'source_year': 2000, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I214'], 'decision': 'add_owned'},
    {'source_title': 'Spiders', 'source_year': 2000, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I217'], 'decision': 'add_owned'},
    {'source_title': 'Without Warning', 'source_year': 1994, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I244'], 'decision': 'add_owned'},
    {'source_title': 'The Iron Rose', 'source_year': 1973, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I245'], 'decision': 'add_owned'},
    {'source_title': 'Lake Nowhere', 'source_year': 2014, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I254'], 'decision': 'add_owned'},
    {'source_title': 'Bug', 'source_year': 1975, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I257'], 'decision': 'add_owned'},
    {'source_title': "Don't Look Up", 'source_year': 1996, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I258'], 'decision': 'add_owned'},
    {'source_title': 'Alone', 'source_year': 2007, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I262'], 'decision': 'add_owned'},
    {'source_title': 'The Psychic', 'source_year': 1977, 'source_ids': ['Complete Horror Movie List.xlsx|ABC|I264'], 'decision': 'add_owned'},
    {'source_title': 'Friday the 13th: A New Beginning', 'source_year': 1985, 'source_ids': ['Complete Horror Movie List.xlsx|Year|B287', 'Complete Horror Movie List.xlsx|Runtime|B948', 'Complete Horror Movie List.xlsx|IMDB|B1223', 'Complete Horror Movie List.xlsx|Rotten Tomatoes|B1481'], 'decision': 'match', 'target_title': 'Friday the 13th Part V: A New Beginning', 'target_year': 1985},
    {'source_title': 'Prophecy II', 'source_year': 1998, 'source_ids': ['Complete Horror Movie List.xlsx|Year|B553', 'Complete Horror Movie List.xlsx|Runtime|B1275', 'Complete Horror Movie List.xlsx|IMDB|B808', 'Complete Horror Movie List.xlsx|Rotten Tomatoes|B1217'], 'decision': 'match', 'target_title': 'The Prophecy II', 'target_year': 1998},
    {'source_title': 'Exorcist: Season 1', 'source_year': 2016, 'source_ids': ['Complete Horror Movie List.xlsx|Year|B1373', 'Complete Horror Movie List.xlsx|Runtime|B44'], 'decision': 'match', 'target_title': 'The Exorcist: Season 1', 'target_year': 2016},
    {'source_title': 'The Gallows Act II', 'source_year': 2019, 'source_ids': ['Complete Horror Movie List.xlsx|Year|B1512', 'Complete Horror Movie List.xlsx|Runtime|B605', 'Complete Horror Movie List.xlsx|IMDB|B1345', 'Complete Horror Movie List.xlsx|Rotten Tomatoes|B1725'], 'decision': 'add_owned'},
    {'source_title': 'The House the Dripped Blood', 'source_year': 1971, 'source_ids': ['Complete Horror Movie List.xlsx|Year|I139', 'Complete Horror Movie List.xlsx|Runtime|I139', 'Complete Horror Movie List.xlsx|IMDB|I298', 'Complete Horror Movie List.xlsx|Rotten Tomatoes|B151'], 'decision': 'match', 'target_title': 'The House that Dripped Blood', 'target_year': 1971},
    {'source_title': 'Body Snatcher', 'source_year': 1945, 'source_ids': ['Complete Horror Movie List.xlsx|Year|I218', 'Complete Horror Movie List.xlsx|Runtime|I218', 'Complete Horror Movie List.xlsx|IMDB|I377', 'Complete Horror Movie List.xlsx|Rotten Tomatoes|B289'], 'decision': 'match', 'target_title': 'The Body Snatcher', 'target_year': 1945},
    {'source_title': 'The Butterfly Effect', 'source_year': 2004, 'source_ids': ['Complete Horror Movie List.xlsx|IMDB|B76', 'Complete Horror Movie List.xlsx|Rotten Tomatoes|B1204'], 'decision': 'match', 'target_title': 'Butterfly Effect', 'target_year': 2004},
    {'source_title': 'The Apparition', 'source_year': 2012, 'source_ids': ['Complete Horror Movie List.xlsx|IMDB|B1380'], 'decision': 'match', 'target_title': 'The Apparation', 'target_year': 2012},
    {'source_title': 'Metropolis', 'source_year': 1927, 'source_ids': ['Complete Horror Movie List.xlsx|Sheet1|A8', 'Horror Movie Picker.xlsm|Movies|A1465'], 'decision': 'add_owned'},
    {'source_title': 'The Northman', 'source_year': 2022, 'source_ids': ['Horror Movie Picker.xlsm|Movies|A808'], 'decision': 'add_owned'}]



# Reviewed classifications. A long runtime alone does not make a title television.
# Bonus content stays in the collection but is excluded from movie selection.
CLASSIFICATION_DECISIONS = [
    ("Crystal Lake Memories", 2013, "movie"),
    ("Cursed Films II", 2022, "tv"),
    ("In Search of Darkness Part II: A Journey Into Iconic '80s Horror", 2020, "movie"),
    ("In Search of Darkness: A Journey Into Iconic '80s Horror", 2019, "movie"),
    ("In Search of Darkness: Part III A Journey Into Iconic '80s Horror", 2022, "movie"),
    ("It", 1990, "tv"),
    ("The Tommyknockers", 1993, "tv"),
    ("Woodlands Dark and Days Bewitched: A History of Folk Horror", 2021, "movie"),
    ("Golden Years", 1991, "tv"),
    ("King Kong", 2005, "movie"),
    ("Kwaidan", 1964, "movie"),
    ("Never Sleep Again: The Elm Street Legacy", 2010, "movie"),
    ("Salem's Lot", 2004, "tv"),
    ("The Nightmare Series Encyclopedia", 1999, "bonus"),
]
CLASSIFICATION_LOOKUP = {(title.casefold(), year): kind
                         for title, year, kind in CLASSIFICATION_DECISIONS}


def clean_title(value):
    if value is None:
        return ""
    if isinstance(value, (datetime, date)):
        key = (value.year, value.month, value.day)
        if key not in DATE_TITLES:
            raise ValueError(f"Unconfirmed date-formatted title: {value}")
        return DATE_TITLES[key]
    if isinstance(value, bool) or not isinstance(value, (str, int, float)):
        raise ValueError(f"Unexpected title value: {value!r}")
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split())


def parse_release_date(value):
    if isinstance(value, (datetime, date)):
        return value.year, value.month, value.day
    text = str(value).strip()
    text = DATE_CORRECTIONS.get(text, text)
    if re.fullmatch(r"\d{4}", text):
        year = int(text)
        if 1 <= year <= 9999:
            return year, None, None
    match = re.fullmatch(r"([A-Za-z]+)\s*/\s*(\d{4})", text)
    if match:
        months = {name: i for i, name in enumerate(
            ("jan", "feb", "mar", "apr", "may", "jun", "jul", "aug",
             "sep", "oct", "nov", "dec"), start=1)}
        month = months.get(match.group(1).lower()[:3])
        year = int(match.group(2))
        if month and 1 <= year <= 9999:
            return year, month, None
    raise ValueError(f"Unrecognized release date: {value!r}")


def get_watch_status(cell):
    if cell.fill.patternType is None:
        return "unwatched"
    if cell.fill.patternType == "solid":
        color = cell.fill.fgColor
        if color.type == "rgb":
            if color.rgb == "FF00B0F0":
                return "watched"
            if color.rgb == "FFFFC000":
                return "started"
        if color.type == "theme" and color.theme == 7 and color.tint == 0:
            return "started"
    return "needs_review"


def get_season_number(title):
    match = re.search(r"\bseason\s+(\d+)\b", title, re.IGNORECASE)
    return int(match.group(1)) if match else None


def get_media_type(title, year=None):
    name = title.casefold()
    confirmed = CLASSIFICATION_LOOKUP.get((name, year))
    if confirmed is not None:
        return confirmed
    if (get_season_number(title) is not None or name in TV_TITLES
            or name.startswith(("american horror story:", "channel zero:"))):
        return "tv"
    return "movie"


def make_title_key(title, year):
    name = title.casefold().replace(f"({year})", "")
    name = " ".join(name.split())
    for article in ("the", "a", "an"):
        suffix = f", {article}"
        if name.endswith(suffix):
            name = article + " " + name[:-len(suffix)]
            break
    # Outside the loop: every title must receive a key.
    return " ".join(name.split()), year


def checked_number(value, minimum, maximum=None, whole=False):
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        raise ValueError(f"Expected a number, received {value!r}")
    if not math.isfinite(value) or value < minimum:
        raise ValueError(f"Invalid numeric value: {value!r}")
    if maximum is not None and value > maximum:
        raise ValueError(f"Value exceeds {maximum}: {value!r}")
    if whole and int(value) != value:
        raise ValueError(f"Expected whole minutes: {value!r}")
    return int(value) if whole else float(value)


def write_json(path, value):
    with path.open("w", encoding="utf-8") as file:
        json.dump(value, file, indent=2, ensure_ascii=False, default=str,
                  allow_nan=False)


def write_csv(path, rows, columns):
    with path.open("w", newline="", encoding="utf-8-sig") as file:
        writer = csv.DictWriter(file, fieldnames=columns)
        writer.writeheader()
        writer.writerows(rows)


def read_block(sheet, filename, columns, start, rt_scale, issues):
    """Read one table block. Column order: title, date, runtime, status, IMDb, RT."""
    records = []
    for row in range(start, sheet.max_row + 1):
        cells = [sheet.cell(row, column) for column in columns]
        if cells[0].value is None or not str(cells[0].value).strip():
            continue
        source_id = f"{filename}|{sheet.title}|{cells[0].coordinate}"
        raw = [cell.value for cell in cells]
        # A documented workbook total is not a title.
        if str(cells[0].value).strip().casefold().startswith("total:"):
            issues.append({"source_id": source_id, "kind": "summary_row",
                           "detail": str(cells[0].value)})
            continue
        try:
            title = clean_title(cells[0].value)
            year, month, day = parse_release_date(cells[1].value)
            runtime = checked_number(cells[2].value, 1, whole=True)
            imdb = checked_number(cells[4].value, 0, 10)
            rt = checked_number(cells[5].value, 0, rt_scale)
            if rt is not None:
                rt = round(rt * 100 / rt_scale, 2)
            if filename == PICKER_FILE:
                status = {True: "watched", False: "unwatched"}.get(cells[3].value)
                status = status or "needs_review"
            else:
                status = get_watch_status(cells[3])
            records.append({
                "source_id": source_id, "source_file": filename,
                "source_sheet": sheet.title, "source_row": row,
                "source_cell": cells[0].coordinate, "raw_values": raw,
                "title": title, "release_year": year, "release_month": month,
                "release_day": day, "runtime_minutes": runtime,
                "watch_status": status, "imdb_rating": imdb,
                "rotten_tomatoes_rating": rt,
            })
        except ValueError as error:
            issues.append({"source_id": source_id, "kind": "unparsed_row",
                           "detail": str(error), "raw_values": raw})
    return records


def suggest_matches(record, titles):
    """Suggest candidates for a human. This never merges records."""
    name, year = make_title_key(record["title"], record["release_year"])
    name = re.sub(r"[^\w\s]", "", name)
    candidates = []
    for title in titles:
        if abs(title["release_year"] - year) > 1:
            continue
        other, _ = make_title_key(title["title"], title["release_year"])
        other = re.sub(r"[^\w\s]", "", other)
        similarity = SequenceMatcher(None, name, other).ratio()
        # Runtime agreement is supporting evidence, not proof of identity.
        same_runtime = (record["runtime_minutes"] is not None
                        and record["runtime_minutes"] == title["runtime_minutes"])
        if similarity < 0.35 or (similarity < 0.60 and not same_runtime):
            continue
        score = similarity + (0.10 if same_runtime else 0)
        candidates.append((score, title["title_id"],
                           f'{title["title"]} ({title["release_year"]})'))
    candidates.sort(reverse=True)
    return candidates[:3]


def main():
    missing = [str(ORIGINAL / name) for name in (MAIN_FILE, PICKER_FILE)
               if not (ORIGINAL / name).is_file()]
    if missing:
        raise FileNotFoundError("Missing original file(s):\n" + "\n".join(missing))
    issues, source_records, archive, file_hashes = [], [], {}, {}
    for filename in (MAIN_FILE, PICKER_FILE):
        path = ORIGINAL / filename
        file_hashes[filename] = hashlib.sha256(path.read_bytes()).hexdigest()
        # data_only uses Excel's saved formula values; it does not run formulas/macros.
        with warnings.catch_warnings(record=True) as notices:
            warnings.simplefilter("always")
            workbook = openpyxl.load_workbook(path, data_only=True)
        for notice in notices:
            issues.append({"source_id": filename, "kind": "reader_warning",
                           "detail": str(notice.message)})
        try:
            # Preserve all nonempty cells, including calendar, notes and side lists.
            archive[filename] = {}
            for sheet in workbook:
                archive[filename][sheet.title] = [
                    {"cell": cell.coordinate, "value": cell.value,
                     "format": cell.number_format, "fill": cell.fill.patternType,
                     "color_type": cell.fill.fgColor.type,
                     "color_value": cell.fill.fgColor.index,
                     "tint": cell.fill.fgColor.tint}
                    for row in sheet for cell in row if cell.value is not None]
            if filename == MAIN_FILE:
                for name in ("Watched", "ABC", "Year", "Runtime", "IMDB",
                             "Rotten Tomatoes"):
                    source_records.extend(read_block(workbook[name], filename,
                        (2, 3, 4, 5, 6, 7), 2, 1, issues))
                    # I:N contains additional lists on several source tabs.
                    source_records.extend(read_block(workbook[name], filename,
                        (9, 10, 11, 12, 13, 14), 2, 1, issues))
                source_records.extend(read_block(workbook["Sheet1"], filename,
                    (1, 2, 3, 4, 5, 6), 1, 1, issues))
                wanted = [{"source_row": row, "entry": cell.value}
                          for row in range(1, workbook["Wanted"].max_row + 1)
                          if (cell := workbook["Wanted"].cell(row, 1)).value]
            else:
                source_records.extend(read_block(workbook["Movies"], filename,
                    (1, 2, 4, 7, 5, 6), 2, 100, issues))
        finally:
            workbook.close()

    baseline = [record for record in source_records
                if record["source_file"] == MAIN_FILE
                and record["source_sheet"] == "Watched"
                and record["source_cell"].startswith("B")]
    fatal = [issue for issue in issues if issue["kind"] == "unparsed_row"
             and issue["source_id"].startswith(MAIN_FILE + "|Watched|B")]
    if fatal or not baseline:
        raise ValueError("Cannot prepare baseline: invalid Watched records. "
                         + str(fatal[:5]))

    titles, ratings, copy_review = [], [], []
    index = defaultdict(list)
    chosen_records = {}
    records_by_id = {record["source_id"]: record for record in source_records}
    records_by_group = defaultdict(list)
    for record in source_records:
        records_by_group[(record["title"].casefold(), record["release_year"])].append(record)

    def add_title(record, title_id, ownership_basis, field_sources=None):
        title = {key: record[key] for key in (
            "title", "release_year", "release_month", "release_day",
            "runtime_minutes", "watch_status")}
        title.update(title_id=title_id, imdb_id=None,
                     media_type=get_media_type(record["title"], record["release_year"]),
                     season_number=get_season_number(record["title"]),
                     source_id=record["source_id"], ownership_confirmed=True,
                     ownership_basis=ownership_basis,
                     field_sources=field_sources or {})
        titles.append(title)
        index[make_title_key(title["title"], title["release_year"])].append(title)
        chosen_records[title_id] = record
        for source, field in (("IMDb", "imdb_rating"),
                              ("Rotten Tomatoes", "rotten_tomatoes_rating")):
            if record[field] is not None:
                ratings.append({"rating_id": len(ratings) + 1, "title_id": title_id,
                                "rating_source": source, "rating_value": record[field],
                                "date_checked": None})
        copy_review.append({"title_id": title_id, "title": title["title"],
                            "release_year": title["release_year"],
                            "copy_count": "", "format": "", "edition": "",
                            "runtime_override_minutes": ""})
        return title

    for record in baseline:
        add_title(record, record["source_row"] - 1, "Watched collection worksheet")

    approved_targets, decision_audit = {}, []
    added_count = 0
    for decision in APPROVED_DECISIONS:
        group_key = (decision["source_title"].casefold(), decision["source_year"])
        group = records_by_group.get(group_key, [])
        # Stop if an edited workbook moved/replaced a reviewed source record.
        for source_id in decision["source_ids"]:
            record = records_by_id.get(source_id)
            if (record is None or
                    (record["title"].casefold(), record["release_year"]) != group_key):
                raise ValueError("Reviewed source changed or is missing: " + source_id
                                 + ". Keep the original workbooks for this preparation.")
        if group_key in approved_targets:
            raise ValueError("Duplicate approval: " + str(group_key))
        if decision["decision"] == "match":
            matches = index.get(make_title_key(decision["target_title"],
                                               decision["target_year"]), [])
            if len(matches) != 1:
                raise ValueError("Approved match target is missing or ambiguous: "
                                 + decision["target_title"])
            target = matches[0]
        else:
            matches = index.get(make_title_key(decision["source_title"],
                                               decision["source_year"]), [])
            if len(matches) > 1:
                raise ValueError("Owned title has an ambiguous existing match: " + str(group_key))
            if matches:
                target = matches[0]
            else:
                selected = dict(records_by_id[decision["source_ids"][0]])
                field_sources = {}
                # Reuse available metadata without treating missing values as zero.
                # Keep the first reviewed source's value when sources disagree.
                for field in ("release_month", "release_day", "runtime_minutes",
                              "imdb_rating", "rotten_tomatoes_rating"):
                    candidates = [item for item in group if item[field] is not None]
                    selected[field] = candidates[0][field] if candidates else None
                    field_sources[field] = candidates[0]["source_id"] if candidates else None
                selected["watch_status"] = "needs_review"
                target = add_title(selected, max(chosen_records) + 1,
                                   "James confirmed ownership", field_sources)
                added_count += 1
        if "season_number" in decision:
            target["season_number"] = decision["season_number"]
            target["media_type"] = "tv"
        approved_targets[group_key] = target
        decision_audit.append(dict(decision, target_title_id=target["title_id"],
                                   canonical_title=target["title"]))

    reconciliation, conflicts = [], []
    pending_groups = {}
    for record in source_records:
        group_key = (record["title"].casefold(), record["release_year"])
        approved = approved_targets.get(group_key)
        matches = ([approved] if approved else
                   index.get(make_title_key(record["title"], record["release_year"]), []))
        status = ("approved" if approved else "matched") if len(matches) == 1 else "needs_review"
        reconciliation.append({"source_id": record["source_id"],
            "source_title": record["title"], "source_year": record["release_year"],
            "match_status": status,
            "target_title_id": matches[0]["title_id"] if len(matches) == 1 else None})
        if len(matches) != 1:
            if group_key not in pending_groups:
                pending_groups[group_key] = {"record": record, "source_ids": []}
            pending_groups[group_key]["source_ids"].append(record["source_id"])
            continue
        base = matches[0]
        chosen_record = chosen_records[base["title_id"]]
        for field in ("release_year", "release_month", "release_day", "runtime_minutes",
                      "watch_status", "imdb_rating", "rotten_tomatoes_rating"):
            value, chosen = record[field], chosen_record[field]
            if value is not None and value != chosen:
                conflicts.append({"source_id": record["source_id"],
                    "title_id": base["title_id"], "title": base["title"],
                    "field": field, "chosen_value": chosen, "other_value": value,
                    "chosen_source_id": (base["field_sources"].get(field)
                                         or ("Unknown; ownership only confirmed"
                                             if field == "watch_status" and chosen == "needs_review"
                                             else base["source_id"]))})

    reviews = []
    for group in pending_groups.values():
        record = group["record"]
        suggestions = suggest_matches(record, titles)
        reviews.append({"source_title": record["title"],
            "source_year": record["release_year"],
            "source_runtime": record["runtime_minutes"],
            "source_ids": " ; ".join(group["source_ids"]),
            "suggested_title_ids": " ; ".join(str(item[1]) for item in suggestions),
            "suggested_titles": " ; ".join(item[2] for item in suggestions),
            "decision": "", "confirmed_title_id": "", "notes": ""})

    classification_audit = []
    for name, year, kind in CLASSIFICATION_DECISIONS:
        matches = index.get(make_title_key(name, year), [])
        if len(matches) != 1 or matches[0]["media_type"] != kind:
            raise ValueError("Reviewed classification target is missing or ambiguous: " + name)
        classification_audit.append({"title_id": matches[0]["title_id"],
            "title": name, "release_year": year, "media_type": kind,
            "movie_selection_eligible": kind == "movie",
            "basis": "Reviewed classification; user approved"})
    for title in titles:
        # Timed selection must additionally require a known runtime within the limit.
        title["movie_selection_eligible"] = title["media_type"] == "movie"

    validation = []
    for title in titles:
        if title["watch_status"] == "needs_review":
            validation.append({"title_id": title["title_id"], "title": title["title"],
                               "issue": "Watch status unknown; ownership does not establish viewing status"})
        if title["runtime_minutes"] is None:
            validation.append({"title_id": title["title_id"], "title": title["title"],
                               "issue": "Missing runtime; preserve as unknown"})
        if (title["media_type"] == "movie"
                and (title["title"].casefold(), title["release_year"])
                not in CLASSIFICATION_LOOKUP) and (
            "series" in title["title"].casefold()
            or (title["runtime_minutes"] or 0) > 180):
            validation.append({"title_id": title["title_id"], "title": title["title"],
                               "issue": "Review movie/TV type; runtime is only a clue"})

    # Each duplicated source view must be reconciled, not counted as another copy.
    duplicate_keys = [key for key, values in index.items() if len(values) > 1]
    summary = {"baseline_titles": len(baseline), "total_titles": len(titles),
        "approved_match_groups": sum(d["decision"] == "match" for d in APPROVED_DECISIONS),
        "confirmed_owned_groups": sum(d["decision"] == "add_owned" for d in APPROVED_DECISIONS),
        "new_owned_titles_added": added_count, "reviewed_classifications": len(classification_audit),
        "media_counts": dict(Counter(title["media_type"] for title in titles)),
        "watch_counts": dict(Counter(title["watch_status"] for title in titles)),
        "rating_rows": len(ratings), "source_rows_read": len(source_records),
        "source_block_counts": dict(Counter(
            record["source_file"] + " / " + record["source_sheet"]
            + " / " + re.sub(r"\d", "", record["source_cell"])
            for record in source_records)),
        "unresolved_title_groups": len(reviews), "field_conflicts": len(conflicts),
        "baseline_key_collisions": duplicate_keys,
        "validation_items": len(validation), "reader_issues": len(issues),
        "source_sha256": file_hashes,
        "preparation_status": "REVIEW_REQUIRED",
        "copy_inventory_status": "Not verified; copy counts and editions are unknown"}

    OUTPUT.mkdir(parents=True, exist_ok=True)
    for name, data in (("titles_prepared.json", titles), ("ratings_prepared.json", ratings),
                       ("source_records.json", source_records), ("source_archive.json", archive),
                       ("reconciliation.json", reconciliation), ("source_issues.json", issues),
                       ("wishlist.json", wanted), ("summary.json", summary),
                       ("approved_decisions.json", decision_audit),
                       ("classification_decisions.json", classification_audit)):
        write_json(OUTPUT / name, data)
    write_csv(OUTPUT / "title_matches_review.csv", reviews, (
        "source_title", "source_year", "source_runtime", "source_ids",
        "suggested_title_ids", "suggested_titles", "decision", "confirmed_title_id", "notes"))
    write_csv(OUTPUT / "field_conflicts.csv", conflicts, (
        "source_id", "title_id", "title", "field", "chosen_value", "other_value", "chosen_source_id"))
    write_csv(OUTPUT / "copy_inventory_template.csv", copy_review, (
        "title_id", "title", "release_year", "copy_count", "format", "edition",
        "runtime_override_minutes"))
    write_csv(OUTPUT / "validation_review.csv", validation, ("title_id", "title", "issue"))

    readme = f"""STEP 3 PREPARATION RESULTS: CONFIRMED TITLE DECISIONS APPLIED

Original Watched collection: {len(baseline)} titles.
Approved alternate-title groups linked: 127.
James-confirmed owned groups: 91; new title records added: {added_count}.
Prepared titles: {len(titles)}. Rating rows: {len(ratings)}.
Unresolved title groups: {len(reviews)}.

WHAT WAS APPLIED
approved_decisions.json records all 218 decisions and their resulting title IDs.
Existing Watched title IDs, dates, runtimes, ratings and watch statuses are preserved.
Kill Theory and Lost After Dark keep their Watched years (2009 and 2015).
The Twilight Zone (2019) is confirmed as TV Season 1.
All 14 flagged media classifications were reviewed: five TV, eight movies, one bonus disc.
The Nightmare Series Encyclopedia stays in inventory as media_type=bonus.
Movie selection requires movie_selection_eligible=true (media_type=movie).
Timed selection also requires runtime_minutes to be known and within the limit.
Unknown watch statuses must stay separate from unwatched in filters and charts.
New owned titles receive watch_status=needs_review, meaning UNKNOWN, not unwatched.
Their available date, runtime and score values are retained with field-source IDs.
Conflicting values are reported, not silently substituted. Scores have no known check date.
Ownership is confirmed; quantities, formats and editions have not been confirmed.

NEXT REVIEW
1. validation_review.csv: confirm unknown watch statuses, missing runtimes, and
   any movie/TV classifications needing review. Unknown runtimes cannot meet
   a timed selection until resolved. TV content must be excluded from movie selection.
2. field_conflicts.csv: chosen_value is the prepared value; other_value is an
   alternative from another worksheet. Inspect source IDs to trace each difference.
   Repeated views and stale Picker statuses do not override Watched values.
3. source_issues.json: reader warnings, unparsed notes and incomplete side-list entries.
   Confirmed ownership applies to the 91 reviewed groups, not every unparsed note.
4. copy_inventory_template.csv: collect actual copy counts, formats and editions.
   Blank means UNKNOWN, not zero. Repeated worksheets do not establish extra copies.
5. title_matches_review.csv: any NEW unresolved groups, if present. This script
   does not automatically apply manual edits to its output reports.

FILES
titles_prepared.json: combined owned title records and available provenance.
ratings_prepared.json: separate IMDb (0-10) and RT (0-100) rows; missing scores omitted.
reconciliation.json: source links, including approved alternate names and years.
approved_decisions.json: permanent audit of the 127 matches and 91 ownership decisions.
classification_decisions.json: 14 reviewed movie/TV/bonus classifications.
source_records.json: normalized source rows and raw source values.
source_archive.json: saved nonempty cells, formats and fills from all worksheets.
wishlist.json: original Wanted entries archived unchanged; not used as owned inventory.
An owned title may also appear in the old Wanted tab; do not import that archive
as a current wishlist without a separate review.
summary.json: counts and original-workbook SHA256 fingerprints.

These are preparation outputs, not a final database import. Media classification
is provisional. Copy inventory is unknown. Original Excel files are never saved,
formulas are not recalculated and macros are never run. Calendar remains raw.
The JSON archive does not replace the original workbooks.
Re-running regenerates the same IDs and outputs in data/processed/step3.
Copy any manually edited review reports elsewhere before rerunning.
"""
    (OUTPUT / "READ_ME.txt").write_text(readme, encoding="utf-8")
    print("Step 3 automated preparation finished.")
    print(f"Titles: {len(titles)} | Ratings: {len(ratings)}")
    print("Media types:", summary["media_counts"])
    print("Watch statuses:", summary["watch_counts"])
    print(f"Source rows inspected: {len(source_records)}")
    print("Approved matches applied: 127 | Confirmed owned groups: 91")
    print(f"New owned titles added: {added_count}")
    print(f"Unresolved title groups: {len(reviews)}")
    print(f"Field conflicts: {len(conflicts)}")
    print("Status: REVIEW_REQUIRED (title decisions applied; metadata/copies still need review).")
    print(f"Reports saved to: {OUTPUT}")
    print("Next: open READ_ME.txt and validation_review.csv.")


if __name__ == "__main__":
    main()
