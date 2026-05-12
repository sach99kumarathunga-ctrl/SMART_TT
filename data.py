"""
data.py  –  PDF-verified period allocations for all grade groups
All values taken directly from the 2026/2027 Subject Period Allocation Table.
"""

# ── PDF verified subject periods ─────────────────────────────
# IOL = International OL  (Edexcel/Cambridge PED stream Gr 9-10)
# NOL = National OL       (National stream Gr 9-10)
# IAL = International AL  (Edexcel PED stream Gr 11-12)
# NAL = National AL       (National stream Gr 11-12)

GRADE_GROUPS = []

# ─────────────────────────────────────────────────────────────
# GRADE 6  (National, 40 slots/week, target ≤ 40)
# PDF: Eng7 + Mat6 + Sci4 + Sin4 + ICT2 + Soc1 + Rel1 + Art2
#      + Dance1 + Sing1 + SPE1 + Lib1 + PE1 + Assembly1 = 33
# ─────────────────────────────────────────────────────────────
GRADE_GROUPS.append({
    "name":   "Grade 6",
    "file":   "Grade6_AllClasses_Timetable.xlsx",
    "script": "generate_grade6.py",
    "classes": {
        "6A":"NAT","6B":"NAT","6C":"NAT",
        "6D":"NAT","6E":"NAT","6F":"NAT",
    },
    "streams": ["NAT"],
    "stream_colors": {"NAT":"375623"},
    "teachers": [
        ("T01","Ms. Maheshi Hewapathirana","Mathematics",   "NAT"),
        ("T02","Ms. Ikesha",               "Mathematics",   "NAT"),
        ("T03","Ms. Sandali Udara",         "Mathematics",   "NAT"),
        ("T04","Ms. Anuradha Wijethunga",   "Mathematics",   "NAT"),
        ("T05","Ms. Prasadi ICT",           "ICT/Computing", "NAT"),
        ("T06","Ms. Ruwanga",               "ICT/Computing", "NAT"),
        ("T07","Ms. Gimhani Hettiarachchi", "English",       "NAT"),
        ("T08","Ms. Maheli Kulathunga",     "English",       "NAT"),
        ("T09","Ms. Sanduni Neelaja",       "English",       "NAT"),
        ("T10","Ms. Nimnada Jayathilake",   "Eff. Speech",   "NAT"),
        ("T11","Dinusha Nadeeshani",        "Sinhala/Tamil", "NAT"),
        ("T12","Ms. Rumesha",               "Sinhala/Tamil", "NAT"),
        ("T13","Ms. Hasini Rathnayaka",     "Science/Rel",   "NAT"),
        ("T14","Ms. Jancey",                "R.Catholicism", "NAT"),
        ("T15","Ms. Sankalpi",              "Science/Budd",  "NAT"),
        ("T16","Ms. Nawoda",                "Aesthetic/Art", "NAT"),
        ("T17","Ms. Ann",                   "Art/Handwork",  "NAT"),
        ("T18","Ms. Diyathi",               "Buddhism/PE",   "NAT"),
        ("T19","Ms. Harshika Jayalath",     "Buddhism/PE",   "NAT"),
        ("T20","Ms. Shermila",              "English SDR",   "NAT"),
    ],
    "subjects":{
        "NAT":[
            # code, name,              teacher_id, periods/wk, room,   notes
            ("ENG","English Language",  "T07", 7,"R-ENG","PDF: Gr6=7"),
            ("MAT","Mathematics",       "T01", 6,"R-MAT","PDF: Gr6=6"),
            ("SCI","Science",           "T13", 4,"R-SCI","PDF: Gr6=4"),
            ("SIN","Sinhala/Tamil",     "T11", 4,"R-SIN","PDF: Gr6=4"),
            ("ICT","ICT/Computing",     "T05", 2,"R-ICT","PDF: Gr6=2"),
            ("SOC","Social Studies",    "T08", 1,"R-SOC","Alt wks w/ ICT"),
            ("REL","Religion",          "T13", 1,"R-REL","PDF: Gr6=1"),
            ("ART","Art/Handwork",      "T17", 2,"R-ART","PDF: Gr6=2"),
            ("DAN","Cultural Dancing",  "T16", 1,"R-AES","PDF: Gr6=1"),
            ("MUS","Singing",           "T16", 1,"R-MUS","PDF: Gr6=1"),
            ("SPE","Effective Speech",  "T10", 1,"R-ENG","PDF: Gr6=1"),
            ("LIB","Library",           "T07", 1,"R-LIB","PDF: Gr6=1"),
            ("PE", "Physical Education","T18", 1,"R-PE", "PDF: Gr6=1"),
            ("ASM","Assembly",          "T07", 1,"R-HLL","PDF: Gr6=1"),
        ],
    },
})

# ─────────────────────────────────────────────────────────────
# GRADE 7  (National, target ≤ 40)
# PDF: Eng8 + Mat6 + Sci6 + Sin5 + ICT2 + Soc1 + Rel1 + Art1
#      + Dance1 + SPE1 + Lib1 + PE1 + Assembly1 = 35
# ─────────────────────────────────────────────────────────────
GRADE_GROUPS.append({
    "name":   "Grade 7",
    "file":   "Grade7_AllClasses_Timetable.xlsx",
    "script": "generate_grade7.py",
    "classes": {
        "7A":"NAT","7B":"NAT","7C":"NAT",
        "7D":"NAT","7E":"NAT","7F":"NAT",
    },
    "streams": ["NAT"],
    "stream_colors": {"NAT":"375623"},
    "teachers": [
        ("T01","Ms. Maheshi Hewapathirana","Mathematics",   "NAT"),
        ("T02","Ms. Ikesha",               "Mathematics",   "NAT"),
        ("T03","Ms. Sandali Udara",         "Mathematics",   "NAT"),
        ("T04","Ms. Anuradha Wijethunga",   "Mathematics",   "NAT"),
        ("T05","Ms. Tharanji COM SCI",      "ICT/Computing", "NAT"),
        ("T06","Ms. Ruwanga",               "ICT/Computing", "NAT"),
        ("T07","Ms. Gimhani Hettiarachchi", "English",       "NAT"),
        ("T08","Ms. Maheli Kulathunga",     "English",       "NAT"),
        ("T09","Ms. Sanduni Neelaja",       "English",       "NAT"),
        ("T10","Ms. Nimnada Jayathilake",   "Eff. Speech",   "NAT"),
        ("T11","Dinusha Nadeeshani",        "Sinhala/Tamil", "NAT"),
        ("T12","Ms. Rumesha",               "Sinhala/Tamil", "NAT"),
        ("T13","Ms. Diyathi",               "Buddhism/PE",   "NAT"),
        ("T14","Ms. Harshika Jayalath",     "Buddhism",      "NAT"),
        ("T15","Ms. Manodya",               "Buddhism",      "NAT"),
        ("T16","Ms. Jancey",                "R.Catholicism", "NAT"),
        ("T17","Ms. Nawoda",                "Art/Life Skls", "NAT"),
        ("T18","Mr. Sumed",                 "Art/Aesthetic", "NAT"),
        ("T19","Ms. Hasini Rathnayaka",     "Science/Rel",   "NAT"),
        ("T20","Ms. Shermila",              "English SDR",   "NAT"),
    ],
    "subjects":{
        "NAT":[
            ("ENG","English Language",  "T07", 8,"R-ENG","PDF: Gr7=8"),
            ("MAT","Mathematics",       "T01", 6,"R-MAT","PDF: Gr7=6"),
            ("SCI","Science",           "T19", 6,"R-SCI","PDF: Gr7=6"),
            ("SIN","Sinhala/Tamil",     "T11", 5,"R-SIN","PDF: Gr7=5"),
            ("ICT","ICT/Computing",     "T05", 2,"R-ICT","PDF: Gr7=2"),
            ("SOC","Social Studies",    "T08", 1,"R-SOC","PDF: Gr7=1"),
            ("REL","Religion",          "T13", 1,"R-REL","PDF: Gr7=1"),
            ("ART","Art/Handwork",      "T18", 1,"R-ART","PDF: Gr7=1"),
            ("DAN","Cultural Dancing",  "T17", 1,"R-AES","PDF: Gr7=1"),
            ("SPE","Effective Speech",  "T10", 1,"R-ENG","PDF: Gr7=1"),
            ("LIB","Library",           "T07", 1,"R-LIB","PDF: Gr7=1"),
            ("PE", "Physical Education","T13", 1,"R-PE", "PDF: Gr7=1"),
            ("ASM","Assembly",          "T07", 1,"R-HLL","PDF: Gr7=1"),
        ],
    },
})

# ─────────────────────────────────────────────────────────────
# GRADE 8  (National, target ≤ 40)
# PDF: Eng6 + Mat6 + Sci6 + Sin5 + ICT2 + Rel1 + Art2 + Dance1
#      + SPE1 + Lib1 + PE1 + SDR1 + Assembly1 = 34
# ─────────────────────────────────────────────────────────────
GRADE_GROUPS.append({
    "name":   "Grade 8",
    "file":   "Grade8_AllClasses_Timetable.xlsx",
    "script": "generate_grade8.py",
    "classes": {
        "8A":"NAT","8B":"NAT","8C":"NAT","8D":"NAT","8E":"NAT",
    },
    "streams": ["NAT"],
    "stream_colors": {"NAT":"843C0C"},
    "teachers": [
        ("T01","Ms. Maheshi Hewapathirana","Mathematics",   "NAT"),
        ("T02","Ms. Ikesha",               "Mathematics",   "NAT"),
        ("T03","Ms. Sandali Udara",         "Mathematics",   "NAT"),
        ("T04","Ms. Tharanji COM SCI",      "ICT/Computing", "NAT"),
        ("T05","Ms. Ruwanga",               "ICT/Computing", "NAT"),
        ("T06","Ms. Gimhani Hettiarachchi", "English",       "NAT"),
        ("T07","Ms. Maheli Kulathunga",     "English",       "NAT"),
        ("T08","Ms. Shermila",              "English SDR",   "NAT"),
        ("T09","Ms. Sewwandi",              "Sinhala/Tamil", "NAT"),
        ("T10","Dinusha Nadeeshani",        "Sinhala/Tamil", "NAT"),
        ("T11","Ms. Sineshi",               "Buddhism",      "NAT"),
        ("T12","Ms. Harshika Jayalath",     "Buddhism",      "NAT"),
        ("T13","Ms. Jancey",                "R.Catholicism", "NAT"),
        ("T14","Ms. Hasini Rathnayaka",     "Science",       "NAT"),
        ("T15","Ms. Achini (Chemistry)",    "Science",       "NAT"),
        ("T16","Ms. Dulshani Jayabahu",     "Sinhala/PE",    "NAT"),
        ("T17","Ms. Nawoda",                "Aesthetic/Art", "NAT"),
        ("T18","Ms. Ann",                   "Art/Handwork",  "NAT"),
    ],
    "subjects":{
        "NAT":[
            ("ENG","English Language",  "T06", 6,"R-ENG","PDF: Gr8=6"),
            ("MAT","Mathematics",       "T01", 6,"R-MAT","PDF: Gr8=6"),
            ("SCI","Science",           "T14", 6,"R-SCI","PDF: Gr8=6"),
            ("SIN","Sinhala/Tamil",     "T09", 5,"R-SIN","PDF: Gr8=5"),
            ("ICT","ICT/Computing",     "T04", 2,"R-ICT","PDF: Gr8=2"),
            ("REL","Religion",          "T11", 1,"R-REL","PDF: Gr8=1"),
            ("ART","Art/Handwork",      "T17", 2,"R-ART","PDF: Gr8=2"),
            ("DAN","Cultural Dancing",  "T17", 1,"R-AES","PDF: Gr8=1"),
            ("SPE","Effective Speech",  "T08", 1,"R-ENG","PDF: Gr8=1"),
            ("LIB","Library",           "T06", 1,"R-LIB","Gr8: last Eng period"),
            ("PE", "Physical Education","T16", 1,"R-PE", "PDF: Gr8=1"),
            ("SDR","Speech Drama",      "T08", 1,"R-SDR","PDF: Gr8=1"),
            ("ASM","Assembly",          "T06", 1,"R-HLL","PDF: Gr8=1"),
        ],
    },
})

# ─────────────────────────────────────────────────────────────
# GRADE 9  (PED + NAT, target ≤ 40 each)
# IOL Sci: Mat7+Eng7+Bio4+Chem4+Phy4+CS5+Sin2+SPE1+PE2+Dance2+Assembly1 = 39 ✓
# IOL Com: Mat7+Eng7+Chem4+Com3+CS5+Sin2+SPE1+PE2+Assembly1            = 32 ✓
# NOL:     Mat7+Eng7+Sci5+Sin4+His2+Com3+ICT3+Rel1+PE2+Dance2+Asm1     = 37 ✓
# ─────────────────────────────────────────────────────────────
GRADE_GROUPS.append({
    "name":   "Grade 9",
    "file":   "Grade9_AllClasses_Timetable.xlsx",
    "script": "generate_grade9.py",
    "classes": {
        "9 Nat A":        "NAT",
        "9 Nat B":        "NAT",
        "9 PED Sci A":    "PED",
        "9 PED Sci B":    "PED",
        "9 PED Commerce": "PED",
    },
    "streams": ["PED","NAT"],
    "stream_colors": {"PED":"2E75B6","NAT":"375623"},
    "teachers": [
        ("ET01","Ms. Achini (Chemistry)",  "Chemistry",     "PED"),
        ("ET02","Ms. Asha",                "Biology",       "PED"),
        ("ET03","Mr. Radun Wickramage",     "Physics",       "PED"),
        ("ET04","Ms. Gayani",              "Science/Chem",  "PED"),
        ("ET05","Ms. Naslina",             "Science",       "PED"),
        ("ET06","Mr. Amila",               "Mathematics",   "PED"),
        ("ET07","Ms. Sachini",             "CS/ICT",        "PED"),
        ("ET08","Mr. Clive",               "English",       "PED"),
        ("ET09","Ms. Shermila",            "Eff. Speech",   "PED"),
        ("ET10","Ms. Apeksha",             "English",       "PED"),
        ("ET11","Ms. Sewwandi",            "Sinhala/Tamil", "PED"),
        ("ET12","Ms. Disna",               "Sinhala/Tamil", "PED"),
        ("ET13","Ms. Sonali single awards","Science Award", "PED"),
        ("ET14","Ms. Sanduni Pinnawala",   "Science",       "PED"),
        ("NT01","Ms. Vishwani",            "Mathematics",   "NAT"),
        ("NT02","Mr. Nalinda",             "Mathematics",   "NAT"),
        ("NT03","Ms. Harshi",              "Science",       "NAT"),
        ("NT04","Mr. Clive",               "English",       "NAT"),
        ("NT05","Ms. Apeksha",             "English",       "NAT"),
        ("NT06","Ms. Sewwandi",            "Sinhala/Tamil", "NAT"),
        ("NT07","Ms. Disna",               "Sinhala/Tamil", "NAT"),
        ("NT08","Ms. Manoja",              "History/Geo",   "NAT"),
        ("NT09","Ms. Virani ICT",          "ICT",           "NAT"),
        ("NT10","Ms. Jabir",               "Islam",         "NAT"),
        ("NT11","Ms. Hasini Rathnayaka",   "Buddhism",      "NAT"),
        ("NT12","Ms. Jancey",              "R.Catholicism", "NAT"),
    ],
    "subjects":{
        "PED":[
            # PDF IOL: CS/ICT=5, Math=7, English=7, Bio=4, Chem=4, Phy=4, Sin=2, SPE=1, PE=2, Dance=2, Asm=1
            ("MAT","Mathematics",       "ET06", 7,"R-MAT","PDF IOL: 7"),
            ("ENG","English",           "ET10", 7,"R-ENG","PDF IOL: 7"),
            ("BIO","Biology",           "ET02", 4,"R-BIO","PDF IOL: 4 | Sci A&B only"),
            ("CHE","Chemistry",         "ET01", 4,"R-CHE","PDF IOL: 4"),
            ("PHY","Physics",           "ET03", 4,"R-PHY","PDF IOL: 4 | Sci A&B only"),
            ("CS", "CS/ICT",            "ET07", 5,"R-ICT","PDF IOL: 5 ✓"),
            ("COM","Commerce/Lit",      "ET13", 3,"R-COM","PDF IOL: 3 | Commerce only"),
            ("SIN","Sinhala/Tamil",     "ET11", 2,"R-SIN","PDF IOL: 2"),
            ("SPE","Effective Speech",  "ET09", 1,"R-ENG","PDF IOL: 1"),
            ("PE", "Physical Education","ET04", 2,"R-PE", "PDF IOL: 2"),
            ("DAN","Cultural Dancing",  "ET04", 2,"R-AES","PDF IOL: 2"),
            ("ASM","Assembly",          "ET10", 1,"R-HLL","PDF: 1"),
        ],
        "NAT":[
            # PDF NOL: Math=7, Eng=7, Sci=5, Sin=4, His=2, Com=3, ICT=3, Rel=1, PE=2, Dance=2, Asm=1
            ("MAT","Mathematics",       "NT01", 7,"R-MAT","PDF NOL: 7"),
            ("SCI","Science",           "NT03", 5,"R-SCI","PDF NOL: 5"),
            ("ENG","English",           "NT04", 7,"R-ENG","PDF NOL: 7"),
            ("SIN","Sinhala/Tamil",     "NT06", 4,"R-SIN","PDF NOL: 4"),
            ("HIS","History",           "NT08", 2,"R-HIS","PDF NOL: 2"),
            ("COM","Commerce",          "NT05", 3,"R-COM","PDF NOL: 3"),
            ("ICT","ICT",               "NT09", 3,"R-ICT","PDF NOL: 3"),
            ("REL","Religion",          "NT11", 1,"R-REL","PDF NOL: 1"),
            ("PE", "Physical Education","NT08", 2,"R-PE", "PDF NOL: 2"),
            ("DAN","Cultural Dancing",  "NT08", 2,"R-AES","PDF NOL: 2"),
            ("ASM","Assembly",          "NT04", 1,"R-HLL","PDF: 1"),
        ],
    },
})

# ─────────────────────────────────────────────────────────────
# GRADE 10  (same structure as Grade 9, ≤ 40 slots)
# ─────────────────────────────────────────────────────────────
GRADE_GROUPS.append({
    "name":   "Grade 10",
    "file":   "Grade10_AllClasses_Timetable.xlsx",
    "script": "generate_grade10.py",
    "classes": {
        "10 Nat":       "NAT",
        "10 Int X":     "NAT",
        "10 PED Sci A": "PED",
        "10 PED Sci B": "PED",
        "10 PED Com":   "PED",
    },
    "streams": ["PED","NAT"],
    "stream_colors": {"PED":"2E75B6","NAT":"4A235A"},
    "teachers": [
        ("ET01","Ms. Achini (Chemistry)",  "Chemistry",     "PED"),
        ("ET02","Ms. Vidya (Bio)",         "Biology",       "PED"),
        ("ET03","Ms. Asha",                "Biology",       "PED"),
        ("ET04","Mr. Radun Wickramage",     "Physics",       "PED"),
        ("ET05","Ms. Sanduni Premathilake","Science",       "PED"),
        ("ET06","Ms. Gayani",              "Science/Chem",  "PED"),
        ("ET07","Mr. Amila",               "Mathematics",   "PED"),
        ("ET08","Ms. Sachini",             "CS/ICT",        "PED"),
        ("ET09","Ms. Vindya",              "English/Lit",   "PED"),
        ("ET10","Ms. Shermila",            "Eff. Speech",   "PED"),
        ("ET11","Ms. Sewwandi",            "Sinhala/Tamil", "PED"),
        ("ET12","Ms. Sanduni Pinnawala",   "Science",       "PED"),
        ("ET13","Ms. Sonali single awards","Science Award", "PED"),
        ("NT01","Ms. Vishwani",            "Mathematics",   "NAT"),
        ("NT02","Ms. Naslina",             "Mathematics",   "NAT"),
        ("NT03","Mr. Amila",               "Mathematics",   "NAT"),
        ("NT04","Ms. Harshi",              "Science",       "NAT"),
        ("NT05","Mr. Clive",               "English",       "NAT"),
        ("NT06","Ms. Sewwandi",            "Sinhala/Tamil", "NAT"),
        ("NT07","Ms. Disna",               "Sinhala/Tamil", "NAT"),
        ("NT08","Ms. Manoja",              "History/Geo",   "NAT"),
        ("NT09","Ms. Virani ICT",          "ICT",           "NAT"),
        ("NT10","Ms. Jabir",               "Islam",         "NAT"),
        ("NT11","Ms. Hasini Rathnayaka",   "Buddhism",      "NAT"),
        ("NT12","Ms. Jancey",              "R.Catholicism", "NAT"),
    ],
    "subjects":{
        "PED":[
            ("MAT","Mathematics",       "ET07", 7,"R-MAT","PDF IOL: 7"),
            ("ENG","English",           "ET09", 7,"R-ENG","PDF IOL: 7"),
            ("BIO","Biology",           "ET02", 4,"R-BIO","PDF IOL: 4 | Sci A&B only"),
            ("CHE","Chemistry",         "ET01", 4,"R-CHE","PDF IOL: 4"),
            ("PHY","Physics",           "ET04", 4,"R-PHY","PDF IOL: 4 | Sci A&B only"),
            ("CS", "CS/ICT",            "ET08", 5,"R-ICT","PDF IOL: 5 ✓"),
            ("COM","Commerce/Lit",      "ET13", 3,"R-COM","PDF IOL: 3 | Commerce only"),
            ("SIN","Sinhala/Tamil",     "ET11", 2,"R-SIN","PDF IOL: 2"),
            ("SPE","Effective Speech",  "ET10", 1,"R-ENG","PDF IOL: 1"),
            ("PE", "Physical Education","ET04", 2,"R-PE", "PDF IOL: 2"),
            ("DAN","Cultural Dancing",  "ET04", 2,"R-AES","PDF IOL: 2"),
            ("ASM","Assembly",          "ET09", 1,"R-HLL","PDF: 1"),
        ],
        "NAT":[
            ("MAT","Mathematics",       "NT01", 7,"R-MAT","PDF NOL: 7"),
            ("SCI","Science",           "NT04", 5,"R-SCI","PDF NOL: 5"),
            ("ENG","English",           "NT05", 7,"R-ENG","PDF NOL: 7"),
            ("SIN","Sinhala/Tamil",     "NT06", 4,"R-SIN","PDF NOL: 4"),
            ("HIS","History",           "NT08", 2,"R-HIS","PDF NOL: 2"),
            ("COM","Commerce",          "NT06", 3,"R-COM","PDF NOL: 3"),
            ("ICT","ICT",               "NT09", 3,"R-ICT","PDF NOL: 3"),
            ("REL","Religion",          "NT11", 1,"R-REL","PDF NOL: 1"),
            ("PE", "Physical Education","NT08", 2,"R-PE", "PDF NOL: 2"),
            ("DAN","Cultural Dancing",  "NT08", 2,"R-AES","PDF NOL: 2"),
            ("ASM","Assembly",          "NT05", 1,"R-HLL","PDF: 1"),
        ],
    },
})

# ─────────────────────────────────────────────────────────────
# GRADE 11-12  (PED + NAT AL, target ≤ 40 slots)
# IAL Sci: Chem5+Bio5+Phy5+CombMath7+GenEng3+PE2+Asm1+Dance2+Mot1 = 31 ✓
# IAL Com: Com5+Acc5+BST5+GenEng3+PE2+Asm1+CS5+Mot1               = 27 ✓
# NAL Sci: Chem5+Bio5+Phy5+CombMath7+GenEng3+PE2+Asm1+Rel1+Mot1   = 30 ✓
# NAL Com: Com5+Acc5+BST5+GenEng3+PE2+Asm1+Rel1+Mot1              = 23 ✓
# ─────────────────────────────────────────────────────────────
GRADE_GROUPS.append({
    "name":   "Grade 11-12 AL",
    "file":   "Grade11_12_AllClasses_Timetable.xlsx",
    "script": "generate_grade11_12.py",
    "classes": {
        "11 Nat Sci":"NAT","11 PED Sci":"PED","11 PED Com":"PED",
        "12 Nat Sci":"NAT","12 Nat Com":"NAT",
        "12 PED Sci":"PED","12 PED Com":"PED",
    },
    "streams": ["PED","NAT"],
    "stream_colors": {"PED":"1F4E79","NAT":"4A235A"},
    "teachers": [
        ("ET01","Mr. Tharindu (Chem)",    "Chemistry",       "PED"),
        ("ET02","Ms. Hasini Rathnathilaka","Chemistry",      "PED"),
        ("ET03","Ms. Vidya (Bio)",         "Biology",        "PED"),
        ("ET04","Ms. Charuni (Bio)",       "Biology",        "NAT"),
        ("ET05","Ms. Imesha (Physics)",    "Physics",        "PED"),
        ("ET06","Mr. Radun Wickramage",    "Physics",        "PED"),
        ("ET07","Ms. Kavindi",             "Physics",        "PED"),
        ("ET08","Mr. Chinthaka",           "Combined Maths", "PED"),
        ("ET09","Ms. Nimeshika",           "Combined Maths", "NAT"),
        ("ET10","Mr. Nipun",               "Combined Maths", "NAT"),
        ("ET11","Ms. Vindya",              "General English","PED"),
        ("ET12","Ms. Senani",              "Commerce",       "PED"),
        ("ET13","Ms. Rusiri",              "Biology/Sci",    "NAT"),
        ("ET14","Mr. Sanjeewa",            "Physics/Sci",    "PED"),
        ("ET15","Ms. Hashini Dissanayaka", "CS/ICT",         "PED"),
        ("ET16","Ms. Ashka",               "Economics",      "PED"),
        ("ET17","Ms. Apeksha",             "General English","NAT"),
        ("ET18","Ms. Thakshila",           "Combined Maths", "NAT"),
        ("ET19","Mr. Jabir",               "Islam/Religion", "NAT"),
        ("ET20","Ms. Hasini Rathnayaka",   "Buddhism",       "NAT"),
    ],
    "subjects":{
        "PED":[
            # PDF IAL: Chem5, Bio5, Phy5, CombMath7, GenEng3(=5 from PDF general eng col?), PE2, Asm1
            ("CHE","Chemistry",          "ET01", 5,"R-CHE","PDF IAL: 5"),
            ("BIO","Biology",            "ET03", 5,"R-BIO","PDF IAL: 5"),
            ("PHY","Physics",            "ET05", 5,"R-PHY","PDF IAL: 5"),
            ("CBM","Combined Maths",     "ET08", 7,"R-MAT","PDF IAL: 7"),
            ("ENG","General English",    "ET11", 3,"R-ENG","PDF IAL: 3"),
            ("COM","Commerce",           "ET12", 5,"R-COM","PED Com only"),
            ("CS", "CS/ICT",             "ET15", 5,"R-ICT","PDF IAL: 5 | PED Com only"),
            ("ECO","Economics",          "ET16", 5,"R-ECO","PED Com only"),
            ("PE", "Physical Education", "ET14", 2,"R-PE", "PDF IAL: 2"),
            ("DAN","Cultural Dancing",   "ET12", 2,"R-AES","PDF IAL: 2"),
            ("ASM","Assembly",           "ET11", 1,"R-HLL","PDF: 1"),
            ("MOT","Motivational Speech","ET11", 1,"R-HLL","PDF: 1"),
        ],
        "NAT":[
            # PDF NAL: Chem5, Bio5, Phy5, CombMath7, GenEng3, PE2, Asm1, Rel1
            ("CHE","Chemistry",          "ET01", 5,"R-CHE","PDF NAL: 5 | Nat Sci only"),
            ("BIO","Biology",            "ET04", 5,"R-BIO","PDF NAL: 5 | Nat Sci only"),
            ("PHY","Physics",            "ET06", 5,"R-PHY","PDF NAL: 5 | Nat Sci only"),
            ("CBM","Combined Maths",     "ET09", 7,"R-MAT","PDF NAL: 7"),
            ("ENG","General English",    "ET17", 3,"R-ENG","PDF NAL: 3"),
            ("COM","Commerce",           "ET12", 5,"R-COM","Nat Com only"),
            ("ACC","Accounting",         "ET08", 5,"R-ACC","Nat Com only"),
            ("BST","Business Studies",   "ET08", 5,"R-BST","Nat Com only"),
            ("PE", "Physical Education", "ET14", 2,"R-PE", "PDF NAL: 2"),
            ("ASM","Assembly",           "ET17", 1,"R-HLL","PDF: 1"),
            ("REL","Religion",           "ET20", 1,"R-REL","PDF NAL: 1"),
            ("MOT","Motivational Speech","ET17", 1,"R-HLL","PDF: 1"),
        ],
    },
})
