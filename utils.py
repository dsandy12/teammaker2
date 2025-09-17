"""
===============================================================================
File Name   : utils.py
Description :
    This file implements the helper functions for the SER401 team making tool.

Author      : Doug Sandy
Copyright   : © 2025 Arizona State University. All rights reserved.
Version     : 1.0.0
===============================================================================
"""
from copy import copy
from random import choice

from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.worksheet import Worksheet


# noinspection PyTypeChecker
def copy_cell(ws:Worksheet, source_row:int, source_col:int, dest_row:int, dest_col:int):
    """
    This procedure copies the contents and non-conditional formatting of one worksheet cell to another location
    in the same worksheet.
    :param ws: The worksheet to perform the copy operation in.
    :param source_row: the 1-based row number of the source cell
    :param source_col: the 1-based column number of the source cell
    :param dest_row: the 1-based row number of the destination cell
    :param dest_col: the 1-based column number of the destination cell
    :return: None
    """
    # get the cell objects for the source and destination
    source_cell = ws.cell(source_row, source_col)
    target_cell = ws.cell(dest_row, dest_col)

    if source_cell.data_type == 'f':  # Check if it's a formula
        # perform copy of formulas
        value = source_cell.value

        if isinstance(value,ArrayFormula):
            # array formulas require special handling due to openpyxl object structure
            # Translate addresses in formula based on the relative position of the new cell with respect to the original.
            formula = value.text
            translator = Translator(formula, source_cell.coordinate)
            translated_formula = translator.translate_formula(target_cell.coordinate)
            target_cell.value = ArrayFormula(target_cell.coordinate,translated_formula)
        else:
            # Translate addresses in formula based on the relative position of the new cell with respect to the original.
            formula = value
            translator = Translator(formula, source_cell.coordinate)
            translated_formula = translator.translate_formula(target_cell.coordinate)
            target_cell.value = translated_formula
    else:
        # perform copy of standard cell values
        target_cell.value = source_cell.value

    # copy the cell styling
    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.border = copy(source_cell.border)
        target_cell.fill = copy(source_cell.fill)
        target_cell.number_format = copy(source_cell.number_format)
        target_cell.protection = copy(source_cell.protection)
        target_cell.alignment = copy(source_cell.alignment)

def get_random_project_name() -> str:
    prefixes = [
        "Py", "Go", "JS", "Node", "Data", "Cloud", "AI", "ML", "Web", "Net",
        "Neo", "Crypto", "Dev", "Sys", "IoT", "Bio", "Nano", "UX", "UI", "API",
        "SQL", "NoSQL", "Graph", "Stream", "Edge", "Core", "Micro", "Macro", "Auto", "Infra",
        "Sec", "Ops", "Test", "Log", "Cache", "Grid", "Func", "Lambda", "Event", "Model",
        "Vision", "Speech", "Lang", "Embed", "Tensor", "Prompt", "Script", "Shell", "Rust", "Swift"
    ]
    adjectives = [
        "Fast", "Clean", "Simple", "Smart", "Secure", "Agile", "Robust", "Dynamic", "Modular", "Scalable",
        "Reliable", "Efficient", "Lean", "Portable", "Elegant", "Minimal", "Flexible", "Stable", "Reactive",
        "Intuitive",
        "Lightweight", "Powerful", "Versatile", "Open", "Custom", "Friendly", "Silent", "Parallel", "Atomic", "Native",
        "Bold", "Bright", "Sharp", "Smooth", "Fresh", "Rapid", "Neat", "Tidy", "Solid", "Compact"
    ]
    verbs = [
        "Build", "Serve", "Deploy", "Run", "Stream", "Sync", "Test", "Scan", "Push", "Pull",
        "Compile", "Render", "Train", "Predict", "Analyze", "Transform", "Monitor", "Log", "Cache", "Fetch",
        "Encrypt", "Decode", "Encode", "Parse", "Validate", "Generate", "Detect", "Classify", "Optimize", "Schedule",
        "Track", "Route", "Connect", "Query", "Index", "Sort", "Merge", "Split", "Replay", "Bootstrap"
    ]
    nouns = [
        "API", "Bot", "DB", "Code", "Flow", "Engine", "Script", "Stack", "Core", "Kit",
        "Net", "Model", "Prompt", "Cache", "Grid", "Shell", "Stream", "Tensor", "Lang", "Func",
        "Log", "Test", "Ops", "UI", "UX", "Node", "Graph", "Event", "Queue", "Job",
        "Task", "Agent", "Server", "Client", "Worker", "Cluster", "Repo", "Package", "Module", "Service"
    ]
    suffixes = [
        "Lang", "Stack", "Kit", "Core", "Net", "X", "Flow", "Engine", "Box", "Lab",
        "Space", "Forge", "Base", "Zone", "Cloud", "Grid", "Loop", "Link", "Port", "Scan",
        "Cast", "Stream", "Sync", "Dash", "Track", "Map", "Run", "Pack", "Wrap", "Drop"
    ]
    templates = [
        ["Adjective", "Noun"],
        ["Verb", "Noun"],
        ["Prefix", "Noun"],
        ["Prefix", "Verb", "Noun"],
        ["Noun", "Suffix"],
        ["Prefix", "Adjective", "Noun"],
        ["Verb", "Noun", "Suffix"]
    ]

    # Component map
    component_map = {
        "Prefix": prefixes,
        "Adjective": adjectives,
        "Verb": verbs,
        "Noun": nouns,
        "Suffix": suffixes
    }
    template = choice(templates)
    parts = [choice(component_map[part]) for part in template]
    return "".join(parts)

# noinspection SpellCheckingInspection
def get_random_student_name() -> str:
    """
    return a random student name
    :return: the random name
    """
    first_names = [
        "James", "Jaymes", "Mary", "Marie", "John", "Jon", "Patricia", "Patrice",
        "Robert", "Roberto", "Jennifer", "Jenifer", "Michael", "Mikel", "Linda", "Lynda",
        "William", "Will", "Elizabeth", "Elisabeth", "David", "Davin", "Barbara", "Barbra",
        "Richard", "Rick", "Susan", "Suzanne", "Joseph", "Josef", "Jessica", "Jessika",
        "Thomas", "Tomas", "Sarah", "Sara", "Charles", "Charlie", "Karen", "Karyn",
        "Aaliyah", "Aliyah", "Malik", "Maleek", "Imani", "Emani", "Jalen", "Jaylen",
        "Destiny", "Destinee", "Darius", "Darrius", "Nia", "Nya", "Tyrone", "Tyron",
        "Tanisha", "Tanesha", "Jamal", "Jamaal",
        "Jose", "Josue", "Maria", "María", "Luis", "Luiz", "Carmen", "Karmen",
        "Carlos", "Carlitos", "Isabella", "Isabela", "Juan", "Juán", "Sofia", "Sophia",
        "Miguel", "Mikel", "Valeria", "Valeriya", "Diego", "Diogo", "Lucia", "Lucía",
        "Alejandro", "Alexandro", "Camila", "Camilla", "Antonio", "Antony", "Marisol", "Maricel",
        "Rafael", "Rafa", "Ximena", "Jimena", "Manuel", "Manolo", "Yesenia", "Yessenia",
        "Kevin", "Kevan", "Emily", "Emilee", "Jason", "Jayson", "Angela", "Angella",
        "Eric", "Erik", "Anna", "Ana", "Brian", "Bryan", "Michelle", "Michele",
        "Daniel", "Danial", "Joy", "Joi", "Minh", "Min", "Priya", "Preeya",
        "Kenji", "Kenjie", "Aarav", "Arav", "Mei", "May", "Anjali", "Anjalee",
        "Hiro", "Hero", "Saanvi", "Sanvi", "Jin", "Jinn", "Riya", "Ria",
        "Omar", "Umar", "Layla", "Leila", "Ali", "Aly", "Zara", "Zahra",
        "Hassan", "Hasan", "Noor", "Nur", "Samir", "Sameer", "Yasmin", "Yasmine",
        "Khalid", "Kalid", "Amina", "Ameena",
        "Dakota", "Dakotah", "Cheyenne", "Shyanne", "Navaeh", "Nevaeh", "Talon", "Talin",
        "Kiona", "Kiyona", "Ayita", "Ayeeta", "Elan", "Eilan", "Shania", "Shaniya",
        "Takoda", "Takota", "Mika", "Meeka",
        "Liam", "Lyam", "Chloe", "Khloe", "Ethan", "Etan", "Aria", "Arya",
        "Mason", "Mayson", "Zoe", "Zoey", "Logan", "Logen", "Luna", "Lunna",
        "Jackson", "Jaxon", "Maya", "Maia", "Elijah", "Eliyah", "Leilani", "Leylani",
        "Jayden", "Jaden", "Kai", "Kye", "Sebastian", "Bastian", "Nina", "Nena",
        "Grayson", "Greyson", "Ivy", "Ivi", "Caleb", "Kaleb", "Esme", "Ezme",
        "Jordan", "Jordyn", "Taylor", "Tayler", "Alex", "Alek", "Skyler", "Skylar",
        "Morgan", "Morgyn", "Riley", "Rylee", "Quinn", "Quin", "Avery", "Averie",
        "Casey", "Kacey", "Phoenix", "Phenix"
    ]

    last_names = [
        "Smith", "Johnson", "Williams", "Brown", "Jones", "Miller", "Davis", "Wilson", "Moore", "Taylor",
        "Anderson", "Thomas", "Jackson", "White", "Harris", "Martin", "Thompson", "Garcia", "Martinez", "Robinson",
        "Clark", "Rodriguez", "Lewis", "Lee", "Walker", "Hall", "Allen", "Young", "King", "Wright",
        "Scott", "Torres", "Nguyen", "Hill", "Green", "Adams", "Baker", "Nelson", "Carter", "Mitchell",
        "Washington", "Jefferson", "Booker", "Freeman", "Banks", "Love", "Clay", "Ford", "Ellis", "Reed",
        "Grant", "Hunter", "Spencer", "Chapman", "Gibson", "Dixon", "Porter", "Watts", "Henderson", "Coleman",
        "Gonzalez", "Perez", "Sanchez", "Ramirez", "Cruz", "Flores", "Rivera", "Gomez", "Diaz", "Reyes",
        "Morales", "Ortiz", "Gutierrez", "Chavez", "Ramos", "Vasquez", "Santiago", "Herrera", "Medina", "Jimenez",
        "Kim", "Chen", "Wang", "Li", "Zhang", "Liu", "Chang", "Tan", "Singh", "Patel",
        "Yamamoto", "Khan", "Park", "Ho", "Lin", "Choi", "Tran", "Huang", "Ito", "Gupta",
        "Haddad", "Nasser", "Faruqi", "Rahman", "Aziz", "Khatib", "Saleh", "Abdullah", "Shakir", "Darwish",
        "Barakat", "Sabbagh", "Youssef", "Zayed", "Alami", "Khalil", "Tariq", "Mansour", "Fahmy", "Hamdan",
        "Begay", "Yazzie", "Tso", "Nez", "Blackbear", "Redhawk", "Runningwolf", "Thundercloud", "Whitefeather",
        "Rainwater",
        "Murphy", "O'Brien", "O'Connor", "MacDonald", "Larsen", "Johansson", "Ivanov", "Petrov", "Kowalski", "Novak",
        "Dubois", "Moreau", "Schmidt", "Weber", "Klein", "Rossi", "Greco", "Conti", "Silva", "Costa",
        "Singh", "Kumar", "Sharma", "Patel", "Gupta", "Jain", "Das", "Prasad", "Reddy", "Yadav",
        "Khan", "Ali", "Shaikh", "Ansari", "Qureshi", "Farooqi", "Rahman", "Aziz", "Abdullah", "Saleh",
        "Choudhury", "Ghosh", "Mishra", "Pandey", "Pandit", "Rai", "Roy", "Nair", "Iyer", "Iyengar",
        "Kaur", "Ahluwalia", "Sandhu", "Gill", "Bajwa", "Brar", "Dhillon", "Sidhu", "Pannu", "Chahal",
        "Mehta", "Seth", "Agarwal", "Goel", "Bansal", "Mittal", "Chopra", "Kapoor", "Malhotra", "Verma"
    ]
    return choice(first_names) + " " + choice(last_names)

def get_random_time_range() -> str:
    """
    return a random time range for random student generation
    :return: time range
    """
    times = ['Midnight - 4:00am', '4:00am - 8:00am', '8:00am - Noon', 'Noon - 4:00pm', '4:00pm - 8:00pm', '8:00pm - Midnight']
    return choice(times)

def get_header_column_from_text(ws:Worksheet, match_str:str):
    """
    search the header in a specified worksheet to find a cell with the specified value
    :param match_str: the string value to match:
    :param ws: the worksheet to search
    :return: the column number where the match was found, otherwise None
    """
    # Search through all cells
    for row in ws.iter_rows(1,1):
        for cell in row:
            if cell.value == match_str:
                col_letter, _ = coordinate_from_string(cell.coordinate)
                return column_index_from_string(col_letter)-1
    return None
