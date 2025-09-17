# SER 401 Team Maker

A Python-based tool designed to streamline the assignment of capstone projects to student teams based on preferences, skills, and project requirements.

---

## Features

- Import student and project data from Excel files
- Match teams to projects using highly efficient binning algorithms
- Generate assignment report in Excel format
- Easy to maintain, fully commented code.

---

## Project Overview

This tool automates the matching process between student teams and available capstone projects. 
Team assignment occurs in four distinct phases.  They are:
- ***Phase 1*** - Group students in each course section into teams while making sure students who wish not to work together are not placed in the same team.  In this phase, to the extent possible, the number of teams that have IP restrictions are minimized by placing students with IP restrictions in the same teams as each other.
- ***Phase 2*** - Optimize team assignments by swapping students to improve the following team characteristics:
  - Match the skill levels of each student within the team to one another.
  - Improve overlap in preferred work times between students.
  - Improve pairing of students that would like to be on the same team with one another. 

  Optimization preserves all constraints from Phase 1.
- ***Phase 3*** - Assign projects to student teams, while meeting the following constraints:
  - Required modality for the project (online, campus)
  - Intellectual property requirements of the project (must not be more restrictive than what the students will accept)
- ***Phase 4*** - Optimize project assignments based on student skill set match to skills required by the project.  Constrains from Phase 3 are preserved in this phase.


---

## Installation

### Copy Project Files
The first step in installation is to copy the project files.  To install from github, follow the instructions on github.  To install from a .zip archive, simply unzip the archive to a location of your choice.
### Create Virtual Environment
If you use an IDE, such as Pycharm Community Edition, follow the instructions fromm the IDE vendor to create a virtual environment.  If doing this from the command line, execute the following commands from the project directory:
```
python -m venv .venv
.venv\Scripts\activate (windows)
source .venv/bin/activate (mac)
```
### Install Project Libraries
If you use an IDE, such as Pycharm Community Edition, follow the instructions fromm the IDE to install required libraries.  If doing this from the command line, execute the following commands from the project directory:
```
pip install openpyxl
```
---

## Usage

### Obtaining files
The first step in using this tool is to obtain the input files.  Student surveys can be directly downloaded from Canvas.  The projects list should be obtained from the Capstone Projects Manager.

Once the files are obtained, create a folder structure like the one shown below. A template version of config.json can be found in the sample_data folder of this project.
Student surveys should be placed in subfolders named after their course section number.  The project's Excel file should be placed in the root of the data folder.  The name of each student survey is not important, however, the project file must be named projects.xlsx.
```
└── sample_data/
    ├── 0/             # contains sample student data for section 0
    ├── 1/             # contains sample student data for section 1
    ├── config.json    # configuration file
    └── projects.xlsx  # a sample project file  
```
### Update config.json
Modify the config.json file to reflect the number and type of sections that you will be assigning teams to.  The structure of the config.json file is as follows:
```
  "courses":[
    {
      "section_number":"tbd",  # update this to reflect the section number of our first course
      "modality":"campus",     # update this to reflect the modality of the 
                               #      first course ('campus' or 'online')
      "id": 0                  # this must match the numeric identifier where the student 
                                      surveys were placed
    },
    {
      "section_number":"tbd",  # Add or remove additional sections as needed
      "modality":"online",
      "id":
    }
```
### Update projects.xlsx
Projects.xlsx must have the following header values in the first row of the spreadsheet.  This text is used by the tool to locate columns in which the data is stored.

| Header Value                                                           | Description                                                                                                                                                                                                                                                                                                                                                                             | Notes                                                                                                                                      |
|------------------------------------------------------------------------|-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|--------------------------------------------------------------------------------------------------------------------------------------------|
| 'Project Title *'                                                      | The project title.                                                                                                                                                                                                                                                                                                                                                                      | This data column should already exist in the data provided by the Capstone Projects Manager. There should be no need ot edit or create it. |
| 'What technologies will this project require?  (check any that apply)' | A comma separated list of skills required by the project.                                                                                                                                                                                                                                                                                                                               | This data column should already exist in the data provided by the Capstone Projects Manager. There should be no need ot edit or create it. |
| 'Requires IPR'                                                         | A 1 in this column signifies that students will need to sign an IPR agreement to work on this project.  A 0 indicates that they will not need to.                                                                                                                                                                                                                                       | You may need to create this column and populate it based on information contained in other columns of the project data.                    |
| 'Requires NDA'                                                         | A 1 in this column signifies that students will need to sign an NDA to work on this project.  A 0 indicates that they will not need to.                                                                                                                                                                                                                                                 | You may need to create this column and populate it based on information contained in other columns of the project data.                    |
| 'Modality'                                                             | The reqiured modality of the course. Valid values are 'campus', 'online' or 'all'.  Most projects should have 'all' for this value, however, projects that require special hardware may be best suited to on-campus students.  Project sponsors may also have requested students from a specific population.  Guidance for these fields should come from the Capstone Projects Manager. | You may need to create this column and populate it based on information contained in other columns of the project data.                    |

### Running the program

To execute the program, enter the following command from the command line:
```
python main.py
```
When prompted, select the folder in which your data resides.
The tool takes a few seconds to run.  Once complete, it generates an output file (output.xlsx) in the root of the data folder.

### Output file format
The output file contains multiple worksheet tabs.  The first time it is opened, it may take several minutes to complete formula computations.  It is recommended that you save the file once these computations complete.  The worksheet tabs are as follow:

| Worksheet Tab | Description                                                                                                                                                                                                                                                                                                                                                     | Usage                                                                                                                                                                                    |
|---------------|-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------|
 | Validation | This page validates the student team placement.  In particular, any placement errors will be hilighted with a RED cell background.  Cells with GREEN backgrounds indicate students with positive affinity toward other team members. Due to the many equations on this page, it may take a few minutes to update when changees are made to the underlying data. | If changes need to be made to team assignments, this page can be used to validate that no constraint errors have been introduced.                                                        |
 | Team Data | Includes information about student team assignments.  Each row applies to a different student                                                                                                                                                                                                                                                                   | Useful for assigning students to project teams in Canvas.  If student team assignments need to be modified after running the tool, changes to team assignments can be made to this page. |
| Student Data | Shows tabular representation of student data as it was loaded from the data files.                                                                                                                                                                                                                                                                              | Can be used to view student response details.                                                                                                                                            |
 | Project Data | Shows tabular subset of project data which is relevant to the team assignment process.                                                                                                                                                                                                                                                                          | Can be used to validate that the data import worked properly.                                                                                                                            |

---

## Known Bugs

When run with a random data set of students and projects, the tool sometimes has difficulty assigning projects to teams, even when it appears that a placement can be made.  This error is unlikely to occur (less than 0.01% of the time on random data sets).  This bug can be identified by an error message that looks like this:
```
unable to place project
modality all
target IPR vector: (False, True)
project IPR vector: (False, True)
Traceback (most recent call last):
  File "C:\Users\broth\PycharmProjects\PythonProject\teammaker\Projects.py", line 565, in <module>
    projects.assign_projects_to_student_groups(my_students)
  File "C:\Users\broth\PycharmProjects\PythonProject\teammaker\Projects.py", line 411, in assign_projects_to_student_groups
    assert False
AssertionError
```
Should you encounter this error when attempting to use the tool, changing the Project data set on one or more projects to assign them to specific modalities or make the IPR more restrictive may help avoid this bug.

## Notice
All data found within this project is hypothetical and provided for test purposes only.  Any similarity with actual people, companies, or products is purely coincidental.