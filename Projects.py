"""
===============================================================================
File Name   : Projects.py
Description :
    This file implements the "Projects" collection class for the SER401 team making tool.  This class represents a
    a collection of all the projects that are available to be assigned to student teams.  It provides the project to
    team assignment functions as well as the ability to output the final results.

Author      : Doug Sandy
Copyright   : © 2025 Arizona State University. All rights reserved.
Version     : 1.0.0
===============================================================================
"""
import json
import math
import os
from random import randint, choice

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils.cell import coordinate_from_string
from openpyxl.workbook import Workbook

from Students import Students
from utils import get_random_project_name, copy_cell, get_header_column_from_text


class Projects:
    """
    a class that represents a list of all Projects available to SER401.

    Attributes:
        __items: the list of projects
        __config_data: configuration data read from config.json upon initialization.
        __students: a Students object, containing a list of all students enrolled in SER401
    Methods:
        __init__: initialize the object from a data file
        __output_students: output student information to the output file
        __output_teams: output team information to the output file
        __validate_requirements_met: validate that the ipr/nda requirements can be met by the project set.
        assign_projects_to_student_groups - assign projects to student groups in an optimized manner
        create_output_file - create an output file of the results
    """
    class Project:
        """
        ==================================== Begin Project Class ===========================================
        A class that represents a single project definition provided by sponsor.

        Attributes:
            group_index = the index of the student group that is assigned to the project (or None if unassigned)
            modality = the modality allowed for this project (campus, online, all)
            name = the name of the project.
            number = the project number (used in class as a shorthand for the project)
            priority = the priority of the project, assigned by the capstone project coordinator (2=highest, 0=lowest)
            requires_ipr = True if the sponsor anticipates requiring an IPR agreement for the project
            requires_nda = True if the sponsor anticipates requiring an NDA for the project.
            skills = A list of proficiency categories that are required by the project.
        Methods:
            __init__():  Initialize the project data from the projects.xlsx spreadsheet.
            compute_skills_difference_score: compute the degree of skills match between a team's skill vector and the
                project's requirements.  A value of 0 is a perfect match.  Higher numbers indicate worse matching.
        """
        def __init__(self, row_cells, title_column, skills_column, ipr_column, nda_column, modality_column):
            """
            Initialize the project data from a given Excel worksheet row object
            :param row_cells: a worksheet row object to extract the data from.
                If this argument is missing or None, default values will be assigned.
            """
            self.number = None
            self.name = None
            self.skills = []
            self.requires_ipr = False
            self.requires_nda = False
            self.modality = 'all'
            self.group_index = None
            if row_cells is not None:
                self.number = row_cells[0].row - 1
                self.name = row_cells[title_column].value
                skills_raw = row_cells[skills_column].value.replace(', ',',')
                self.skills = skills_raw.split(',')
                if 'Software Engineering' not in self.skills:
                    self.skills.append('Software Engineering')
                self.requires_ipr = False
                if row_cells[ipr_column].value == 1:
                    self.requires_ipr = True
                self.requires_nda = False
                if row_cells[nda_column].value == 1:
                    self.requires_nda = True
                self.modality = row_cells[modality_column].value.lower()
                assert self.modality in ['campus','online','all'], 'Unknown modality found in input spreadsheet: '+self.modality

        def compute_skills_difference_score(self, team_skills_vector) -> float:
            """
            compute the difference between the team skills vector and the project requirements.  A perfect match will
            result in a score of 0.00.  Mismatch can occur when either the project requires skills that the team does
            not have, or when the team has skills that are not required for the project.
            :param team_skills_vector: a vector of skill categories and their associated team proficiency levels
            :return: 0 for perfect match, otherwise positive number indicating the magnitude of the difference.
            """
            result = 0
            for skill in self.skills:
                if skill in team_skills_vector.keys():
                    # required skill is present
                    result = result + math.pow(1-team_skills_vector[skill],2)
                else:
                    # required skill is not present
                    result = result + math.pow(1,2)
            for skill in team_skills_vector.keys():
                if skill not in self.skills:
                    # not required skill is present
                    result = result + math.pow(0-team_skills_vector[skill],2)
            return math.sqrt(result)
        """
        ==================================== End Project Class ===========================================
        """

    def __init__(self, filepath, random=None):
        """
        Initialize the projects from the projects.xlsx file found in the specified filepath.  This method also
        expects a config.json file to exist in the same specified path.  If the optional parameter random is present,
        a random project set will be generated instead of an actual data set.
        :param filepath:
        :param random: if not None, generate a random data set instead
        """
        self.__items = None
        self.__students = None

        # read the configuration data for this data set
        config_path = os.path.join(filepath,'config.json')
        with open(config_path, 'r') as file:
            self.__config_data = json.load(file)

        if random is None:
            self.__items = []

            # open the projects spreadsheet file
            wb = load_workbook(filename = os.path.join(filepath,'projects.xlsx'), data_only = True)
            ws = wb.active

            # for each row of the worksheet, create a new Project item and add it to the
            title_column = get_header_column_from_text(ws, 'Project Title *')
            assert title_column is not None, 'Project title column not found in projects spreadsheet'
            skills_column = get_header_column_from_text(ws, 'What technologies will this project require?  (check any that apply)')
            assert skills_column is not None, 'Required technology skills not found in projects spreadsheet'
            ipr_column = get_header_column_from_text(ws, 'Requires IPR')
            assert ipr_column is not None, '"Requires IPR" column not found in projects spreadsheet'
            nda_column = get_header_column_from_text(ws, 'Requires NDA')
            assert nda_column is not None, '"Requires NDA" column not found in projects spreadsheet'
            modality_column = get_header_column_from_text(ws, 'Modality')
            assert modality_column is not None, '"Modality" column not found in projects spreadsheet'
            for row_cells in ws.iter_rows(2):
                self.__items.append(
                    Projects.Project(row_cells,title_column,skills_column,ipr_column,nda_column,modality_column))
            wb.close()

    def __output_students(self, wb:Workbook):
        """
        Output the student information to the specified Excel workbook
        :param wb: the workbook to add the data to
        """
        ws = wb['StudentData']
        header = ['Modality', 'Section', 'Name', 'pos_s1', 'pos_s2', 'pos_s3', 'pos_s4', 'neg_s1', 'neg_s2', 'neg_s3', 'neg_s4']
        for prof in self.__students.items[0].proficiencies:
            header.append(prof['category']+' school')
            header.append(prof['category']+' work')
        header = header + ['pref_time1', 'preferred_time1', 'weekend_time1', 'weekend_time2','IPR response','NDA response']
        bold_font = Font(bold=True)
        for column, txt in enumerate(header):
            ws.cell(1, column + 1).value = txt
            ws.cell(1, column + 1).font = bold_font
        row = 2
        for student in self.__students.items:
            column = 1
            ws.cell(row, column).value = student.modality
            column = column + 1
            ws.cell(row, column).value = student.section
            column = column + 1
            ws.cell(row, column).value = student.name
            for idx in range(0,4):
                column = column + 1
                if idx<len(student.pos_students):
                    ws.cell(row, column).value = student.pos_students[idx]
            for idx in range(0,4):
                column = column + 1
                if idx<len(student.neg_students):
                    ws.cell(row, column).value = student.neg_students[idx]
            for skill in student.proficiencies:
                column = column + 1
                ws.cell(row, column).value = skill['academic']
                column = column + 1
                ws.cell(row, column).value = skill['professional']
            for pref_time in student.preferred_times:
                column = column + 1
                ws.cell(row, column).value = pref_time
            column = column + 1
            ws.cell(row, column).value = student.ipr_response
            column = column + 1
            ws.cell(row, column).value = student.nda_response
            row = row+1

    def __output_teams(self, wb:Workbook):
        """
        Output the team information to the specified Excel workbook
        :param wb: the workbook to add the data to
        """
        ws = wb['TeamData']
        header = ['Modality', 'Section', 'ProjectName', 'ProjectNumber', 'Student']
        bold_font = Font(bold=True)
        for column, txt in enumerate(header):
            ws.cell(1, column + 1).value = txt
            ws.cell(1, column + 1).font = bold_font
        row = 2
        for group in self.__students.groups:
            for member in group['members']:
                column = 1
                ws.cell(row, column).value = group['modality']
                column = column + 1
                ws.cell(row, column).value = group['section']
                column = column + 1
                if 'project_index' in group.keys():
                    ws.cell(row, column).value = self.__items[group['project_index']].name
                column = column + 1
                if 'project_index' in group.keys():
                    ws.cell(row, column).value = self.__items[group['project_index']].number
                column = column + 1
                ws.cell(row, column).value = self.__students.items[member].name
                row = row + 1

    def __validate_reqs_met(self, reqs):
        """
        Compare the project portfolio makeup to the student-based course requirements.  Project portfolio requirements
        are:
            - Total number of projects available must be equal to the total number of projects required
            - Total number of projects available to online must be greater than or equal to the online projects required
            - Total number of projects available to campus must be greater than or equal to the campus projects required
            - High priority projects must be able to be allocated to the courses with modality constraints met
            - Total number of projects that require IPR must be equal or less than the total allowed
            - Total number of projects that require NDA, but not IPR must be equal or less than the total allowed
            - Total projects that require IPR by modality must be equal or less than those allowed by modality
            - Total projects that require NDA by modality must be equal or less than those allowed by modality
        :param reqs:
            a list of tuples where with the following keys:
            "course_id":  The id for the particular course
            "course_modality": The modality for the particular course
            "total_projects_required":  (int) the total number of projects required
            "non_ipr_projects": (int) the maximum number of projects that must have neither IPR nor NDA required
            "non_nda_projects": (int) the maximum number of additional projects that must have no NDA required
            "non_ipr_students": (int) the total number of students that will not sign an IPR (with or without NDA)
            "non_nda_students": (int) the number of students that will not sign an NDA (without IPR)
            "total_students"
        :return:
            True if all requirements are met.
        """
        req_totals = {
            'all': {'projects_req':0, 'non_ipr':0, 'non_nda': 0,
                    'accept_none':0, 'accept_any':0,'accept_nda_or_none':0,'accept_ipr_or_none':0},
            'campus': {'projects_req': 0, 'non_ipr': 0, 'non_nda': 0,
                       'accept_none':0, 'accept_any':0,'accept_nda_or_none':0,'accept_ipr_or_none':0},
            'online': {'projects_req':0, 'non_ipr':0, 'non_nda': 0,
                       'accept_none':0,'accept_any':0,'accept_nda_or_none':0,'accept_ipr_or_none':0}}
        for section in reqs:
            req_totals[section['modality']]['projects_req'] = (req_totals[section['modality']]['projects_req'] +
                                                             section['total_projects_required'])
            req_totals[section['modality']]['non_ipr'] = (req_totals[section['modality']]['non_ipr'] +
                                                   section['non_ipr_projects'])
            req_totals[section['modality']]['non_nda'] = (req_totals[section['modality']]['non_nda'] +
                                                        section['non_nda_projects'])
            req_totals[section['modality']]['accept_none'] = (req_totals[section['modality']]['accept_none'] +
                                                              section['accept_none'])
            req_totals[section['modality']]['accept_any'] = (req_totals[section['modality']]['accept_any'] +
                                                             section['accept_any'])
            req_totals[section['modality']]['accept_nda_or_none'] = (req_totals[section['modality']]['accept_nda_or_none'] +
                                                                     section['accept_nda_or_none'])
            req_totals[section['modality']]['accept_ipr_or_none'] = (req_totals[section['modality']]['accept_ipr_or_none'] +
                                                                     section['accept_ipr_or_none'])
            req_totals['all']['projects_req'] = (req_totals['all']['projects_req'] + section['total_projects_required'])
            req_totals['all']['non_ipr'] = (req_totals['all']['non_ipr'] + section['non_ipr_projects'])
            req_totals['all']['non_nda'] = (req_totals['all']['non_nda'] + section['non_nda_projects'])
            req_totals['all']['accept_none'] = req_totals['all']['accept_none'] + section['accept_none']
            req_totals['all']['accept_any'] = req_totals['all']['accept_any'] + section['accept_any']
            req_totals['all']['accept_nda_or_none'] = req_totals['all']['accept_nda_or_none'] + section['accept_nda_or_none']
            req_totals['all']['accept_ipr_or_none'] = req_totals['all']['accept_ipr_or_none'] + section['accept_ipr_or_none']

        proj_totals = {
            'all':    {'count':0,  'has_ipr_only':0, 'has_nda_only': 0, 'has_both':0},
            'campus': {'count': 0, 'has_ipr_only':0, 'has_nda_only': 0, 'has_both':0},
            'online': {'count':0,  'has_ipr_only':0, 'has_nda_only': 0, 'has_both':0}
        }
        for project in self.__items:
            proj_totals[project.modality]['count'] = proj_totals[project.modality]['count'] + 1
            if project.requires_ipr and not project.requires_nda:
                proj_totals[project.modality]['has_ipr_only'] = proj_totals[project.modality]['has_ipr_only'] + 1
            if project.requires_nda and not project.requires_ipr:
                proj_totals[project.modality]['has_nda_only'] = proj_totals[project.modality]['has_nda_only'] + 1
            if project.requires_nda and project.requires_ipr:
                proj_totals[project.modality]['has_both'] = proj_totals[project.modality]['has_both'] + 1
            # totals for all, include all modalities
            if project.modality != 'all':
                proj_totals['all']['count'] = proj_totals['all']['count'] + 1
                if project.requires_ipr and not project.requires_nda:
                    proj_totals['all']['has_ipr_only'] = proj_totals['all']['has_ipr_only'] + 1
                if project.requires_nda and not project.requires_ipr:
                    proj_totals['all']['has_nda_only'] = proj_totals['all']['has_nda_only'] + 1
                if project.requires_nda and project.requires_ipr:
                    proj_totals['all']['has_both'] = proj_totals['all']['has_both'] + 1

        # perform comparisons
        assert proj_totals['all']['count'] == req_totals['all']['projects_req'], \
            ("Wrong number of projects "+str(proj_totals['all']['count'])+" provided, "+
             str(req_totals['all']['projects_req'])+" expected.")
        for modality in ['campus','online','all']:
            assert proj_totals[modality]['count'] <= req_totals[modality]['projects_req'], \
                ('Too many projects assigned to "'+modality+'" modality - constraint cannot be met')
            assert (proj_totals[modality]['has_both'] <= req_totals[modality]['projects_req'] -
                    (req_totals[modality]['accept_ipr_or_none'] - req_totals[modality]['accept_none']) -
                    (req_totals[modality]['accept_nda_or_none'] - req_totals[modality]['accept_none'])), \
                ('Too many projects with both IPR and NDA requirements assigned to "'+modality+'" modality - constraint cannot be met')
            assert (proj_totals[modality]['has_ipr_only'] <= req_totals[modality]['projects_req'] -
                    req_totals[modality]['accept_nda_or_none'] - req_totals[modality]['accept_none']), \
                ('Too many projects with IPR/no NDA requirements assigned to "'+modality+'" modality - constraint cannot be met')
            assert (proj_totals[modality]['has_nda_only'] <= req_totals[modality]['projects_req'] -
                    req_totals[modality]['accept_ipr_or_none'] - req_totals[modality]['accept_none']), \
                ('Too many projects with NDA/no IPR requirements assigned to "'+modality+'" modality - constraint cannot be met')

    def create_random_projects(self):
        """
        create a randomized set of projects that meet the constraints for the student courses
        """
        self.__items = []

        # create the number of projects by type and modality
        for group_idx, group in enumerate(self.__students.groups):
            accept_nda, accept_ipr = self.__students.get_group_ipr_restrictions(group_idx)
            # create a blank project
            project = self.Project(None, None, None, None, None, None)

            # complete fields
            project.modality = choice(['all','all','all',group['modality']])
            project.requires_ipr = choice([False,accept_ipr,accept_ipr])
            project.requires_nda = choice([False,accept_nda])
            project.name = get_random_project_name()
            for proficiency in self.__config_data['proficiencies']:
                if proficiency == 'Software Engineering':
                    project.skills.append(proficiency)
                    continue
                if choice([True,False]):
                    project.skills.append(proficiency)
            project.number = len(self.__items)+1
            # add the project into a random position in the item list
            self.__items.insert(randint(0,len(self.__items)),project)

    def assign_projects_to_student_groups(self, students: Students):
        """
        Assign projects to already optimized student groups specified in the "students" parameter.  Optimization will
        happen at a later step in the process.
        :param students: a Students object
        """
        # set the value of the Students member data
        self.__students = students

        # if the projects have not been loaded already, create random projects
        if self.__items is None:
            self.create_random_projects()

        # perform data checking
        self.__validate_reqs_met(self.__students.ipr_tallies)

        # assign projects to student groups, starting with the highest priority projects
        for modality in ['campus', 'online', 'all']:
            for target_proj_ipr, target_proj_nda in [(True, True), (True, False), (False, True), (False, False)]:
                for project_index, project in enumerate(self.__items):
                    if project.group_index is not None:
                        continue
                    if project.modality != modality and modality!='all':
                        continue
                    if project.requires_nda != target_proj_nda or project.requires_ipr != target_proj_ipr:
                        continue
                    # perform group evaluation in three phases, least-accepting groups
                    placed = False
                    for group_phase in ['accepts_no_constrained','accepts_only_single_constrained','accepts_single_constraint', 'accepts_fully_constraints']:
                        for group_index, group in enumerate(self.__students.groups):
                            if group['modality'] != modality and modality!='all':
                                # modality of group does not match the modality of the team
                                continue
                            if 'project_index' in group.keys():
                                # already assigned
                                continue
                            allow_nda, allow_ipr = self.__students.get_group_ipr_restrictions(group_index)
                            if group_phase == 'accepts_only_single_constraint' and not (
                                    (allow_nda and not allow_nda) or (not allow_ipr and allow_nda)):
                                continue
                            if group_phase == 'accepts_single_constraint' and not (allow_nda or allow_ipr):
                                continue
                            if group_phase == 'accepts_fully_constrained' and not (allow_ipr and allow_nda):
                                continue
                            if project.requires_ipr and not allow_ipr:
                                continue
                            if project.requires_nda and not allow_nda:
                                continue
                            project.group_index = group_index
                            self.__students.groups[group_index]['project_index']=project_index
                            placed = True
                            break
                        if placed:
                            break
                    if not placed:
                        print("unable to place project")
                        print("modality "+modality)
                        print("target IPR vector: "+str((target_proj_ipr,target_proj_nda)))
                        print("project IPR vector: " + str((project.requires_ipr, project.requires_nda)))
                        assert False

        self._optimize_project_assignments()

    def create_output_file(self,filepath):
        """
        Create an output file using the existing template, and populate the file with Project, Student, Team, and
        Validation data.
        :param filepath: The path to the folder in which to put the output file.
        """
        # load the template worksheet - it already includes equations and formatting for the validation sheet.
        wb = load_workbook(filename = 'output_template.xlsx')

        # populate the ProjectData sheet
        ws = wb["ProjectData"]
        header = ['Project #','Name', 'SkillsRequired', 'RequiresIPR', 'RequiresNDA', 'Modality']
        bold_font = Font(bold=True)
        for column, txt in enumerate(header):
            ws.cell(1, column+1).value = txt
            ws.cell(1, column + 1).font = bold_font
        for index, project in enumerate(self.__items):
            ws.cell(index+2,1).value = project.number
            ws.cell(index+2,2).value = project.name
            skills_raw = '['
            for skill in project.skills:
                skills_raw = skills_raw + ' ' + skill + ','
            skills_raw = skills_raw[:-1]+']'
            ws.cell(index+2,3).value = skills_raw
            ws.cell(index+2,4).value = project.requires_ipr
            ws.cell(index+2,5).value = project.requires_nda
            ws.cell(index+2,6).value = project.modality

        # create the validation tables
        ws = wb["Validation"]
        for idx in range(len(self.__students.items)):
            if idx == 0:
                continue
            src_row = idx+1
            dst_row = idx+2
            for col in range(1,24):
                copy_cell(ws, src_row, col, dst_row, col)
        self.__output_students(wb)
        self.__output_teams(wb)

        wb.save(os.path.join(filepath,'output.xlsx'))

    def validate_team_assignments(self) -> bool:
        """
        Perform the following checks for each project team assignment
        1. The project assignment meets project modality requirements
        2. The project assignment meets team IPR constraints
        3. The project assignment meets the team NDA constraints

        For each student team perform the following checks:
        1. The students have no negative affinity for each other
        :return: True if no errors, otherwise false
        """
        result = True
        for project in self.__items:
            assigned_team = self.__students.groups[project.group_index]
            # check modality
            if project.modality != assigned_team['modality'] and project.modality != 'all':
                result = False
                print("Assigned team modality does not match project requirement - "+project.name)
            # check ipr
            if project.requires_ipr:
                for member in assigned_team['members']:
                    if self.__students.items[member].ipr_response.lower() == 'no':
                        result = False
                        print('team member "'+self.__students.items[member].name+'" improperly placed in IPR project - '+project.name)
            # check NDA
            if project.requires_nda:
                for member in assigned_team['members']:
                    if self.__students.items[member].nda_response.lower() == 'no':
                        result = False
                        print('team member "'+self.__students.items[member].name+'" improperly placed in NDA project - '+project.name)
        for team in self.__students.groups:
            for s1 in team['members']:
                student1 = self.__students.items[s1]
                for s2 in team['members']:
                    if s2 == s1:
                        continue
                    student2 = self.__students.items[s2]
                    if student1.name in student2.neg_students:
                        result = False
                        print('team member "'+student1.name+'" placed in group with "'+student2.name+'"')
        return result

    def _optimize_project_assignments(self):
        """
        Optimize project assignments based on skill set match to teams.
        """
        print('Optimizing project assignments')
        for iteration in range(1,100):
            print('   pass '+str(iteration),end='')
            swaps_made = 0
            for p1_idx, project1 in enumerate(self.__items):
                # get the current group information for this project
                group1 = self.__students.groups[project1.group_index]
                g1_idx = project1.group_index
                allow_nda1, allow_ipr1 = self.__students.get_group_ipr_restrictions(project1.group_index)
                score1 = project1.compute_skills_difference_score(group1['skills_vector'])

                best_p2_idx = None
                best_g2_idx = None
                for p2_idx, project2 in enumerate(self.__items):
                    if p1_idx == p2_idx:
                        # avoid self swapping
                        continue

                    if project1.modality != project2.modality and project1.modality != 'all' and project2.modality != 'all':
                        # don't swap if modality constraints cannot be met
                        continue

                    # get the current group information for the second project
                    group2 = self.__students.groups[project2.group_index]
                    g2_idx = project2.group_index
                    allow_nda2, allow_ipr2 = self.__students.get_group_ipr_restrictions(project2.group_index)
                    score2 = project2.compute_skills_difference_score(group2['skills_vector'])

                    if ((project1.modality != group2['modality'] and project1.modality != 'all') or
                        (project2.modality != group1['modality'] and project2.modality != 'all')):
                        # don't consider swapping if the course would end up in the wrong modality
                        continue

                    if ((project1.requires_ipr and not allow_ipr2) or (project1.requires_nda and not allow_nda2) or
                        (project2.requires_ipr and not allow_ipr1) or (project2.requires_nda and not allow_nda1)):
                        # don't consider swapping if ipr constraints cannot be met after the swap
                        continue

                    # calculate scores for the new assignment
                    score2_swap = project2.compute_skills_difference_score(group1['skills_vector'])
                    score1_swap = project1.compute_skills_difference_score(group2['skills_vector'])

                    if score1_swap<score1 and score2_swap<score2:
                        best_p2_idx = p2_idx
                        best_g2_idx = g2_idx

                if best_g2_idx is not None:
                    project1.group_index = best_g2_idx
                    self.__items[best_p2_idx].group_index = g1_idx
                    group1['project_index'] = best_p2_idx
                    self.__students.groups[best_g2_idx]['project_index'] = p1_idx
                    swaps_made = swaps_made+1
            print(' - '+str(swaps_made)+' swaps')
            if swaps_made == 0:
                break

if __name__ == "__main__":
    i = 1
    while True:
        # test the project data
        projects = Projects(os.path.join('.','sample_data'), random=True)
        my_students = Students(os.path.join('.','sample_data'), random=True)
        projects.assign_projects_to_student_groups(my_students)
        if not projects.validate_team_assignments():
            assert False, 'test failed'
        i = i+1
        print(f'Completed Test Number '+str(i))
