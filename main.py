"""
===============================================================================
File Name   : main.py
Description :
    This file implements the code entry point for the SER401 team making tool.

Author      : Doug Sandy
Copyright   : © 2025 Arizona State University. All rights reserved.
Version     : 1.0.0
===============================================================================
"""
import tkinter as tk
from tkinter import filedialog
from Projects import Projects
from Students import Students

# initialize tkinter and hide the main window
root = tk.Tk()
root.withdraw()

# get the file path for the data files
folder_path = filedialog.askdirectory(title="select surveys folder")

# load the student data files and place them into optimized teams which obey the student-based constraints
students = Students(folder_path)

# load the projects data and validate that it can meet the requirements implied by the student data set
projects = Projects(folder_path)

# assign the projects to the student teams, optimizing by matching project skills requirements to team abilities
projects.assign_projects_to_student_groups(students)

# output the results
projects.validate_team_assignments()
projects.create_output_file(folder_path)
