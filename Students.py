"""
===============================================================================
File Name   : Students.py
Description :
    This file implements the "Students" collection class for the SER401 team making tool.  This class represents a
    a collection of all the students that are enrolled in SER401.  It provides the team creation and optimization
    functions as well.

Author      : Doug Sandy
Copyright   : © 2025 Arizona State University. All rights reserved.
Version     : 1.0.0
===============================================================================
"""
import json
import os
import warnings
from random import randint, choice

from openpyxl import load_workbook

from utils import get_random_student_name, get_random_time_range


class Students:
    """
    a class that represents a list of all Students enrolled in SER401.

    Attributes:
        items: the list of students (indexable and iterable)
        affinity: a two-dimensional array of student affinities for one another.
        groups: a list of student group dictionary objects, once created.  The structure of the objects is:
            'members': the student number for each student in the group.
            'section': the course section number (as a string) that the group exists in.
            'modality': the modality of the course that the group resides in.
            'no_ipr': if present, this key indicates that the group should not be assigned a project with IPR or NDA
            'no_nda': if present, this key indicates that the group should not be assigned a project with NDA
            'section_index' = an index number that indicates the group number within its section
        index_by_number_of_constraints: a list of the group indexes ordered from most to the least constrained
        index_by_proficiency: a list of the group indexes ordered from the most proficient teams to the least proficient
        ipr_tallies: a list of dictionary objects that describe the IPR constraints for each course section.  The
            structure of the dictionary objects is as follows:
            'modality': course modality,
            'section': course section,
            'total_projects_required': total number of projects required,
            'non_nda_projects': total number of projects that must not have an NDA requirement (excludes IPR projects),
            'non_ipr_projects': total number of projects that must not have any IPR,
            'total_students': total students in section
            'non_nda_students': number of students that will not sign NDA
            'non_ipr_students': number of students that will not sign IPR agreement
        time_affinity: A 2d array that contains number of common preferred work times between student pairs.
    Methods:
        __init__: initialize the object from a data file
        __optimize_groups_by_proficiency: optimize the student groups to match team member competency levels
        __optimize_groups_by_teammate_preference: optimize the groups to maximize positive student affinity
        __optimize_groups_by_time_preferences: optimize the groups to maximize common work times for teammates
        __swap_on_proficiency: helper function to determine if students should be swapped by competency level
        __swap_on_teammate_preference: helper function to determine if students should swap for teammate preference
        __swap_on_time: helper function to determine if students should swap to improve common work time preference
        __compute_group_time_affinity: compute a measure of matching work times for students within the group
        __compute_group_teammate_affinity: compute a measure of affinity that team members have for one another
        __has_negative_affinity: determine if there is negative affinity between a student and members of a group
        __compute_nda_and_ipr_requirements: calculate the ipr_tallies for the groups
        __create_initial_groups - form the initial (unoptimized) groups, abiding by student constraints
        __compute_group_skills_vector - compute a vector of skill levels for proficiency category.  Values will range
                 from 0 to 1, with 1 being the maximum value.
    """
    class Student:
        """
        ==================================== Begin Student Class ===========================================
        A class that represents the survey response given by a single student.  This information is used in the
        team placement and optimization processes.

        Attributes:
            name = The name of the student.
            pos_students = A list of names of students that are preferred teammates.
            neg_students = A list of names of students that should not be placed on the same team.
            proficiencies = A list of dictionaries that describe the student's skill levels in different categories
                The structure of the dictionary is as follows:
                    category - the name of the skill category
                    academic - the self-rated academic proficiency in the category
                    professional - the self-rated professional proficiency in the category
                    score - the proficiency score related to the combination of the academic and professional skills
            preferred_times = A list of times that the student prefers to work
            nda_response = yes/no - whether the student will sign an NDA document
            ipr_response = yes/no - whether the student will sign an IPR agreement
            section = The course section number from the configuration file
            modality = The course modality from the configuration file ('campus', 'online')
            id = A numeric representation of the student that corresponds to its index in the Students collection
            total_person_constraints: the total number of negative placement constraints from this student to
                    other students, or from other students to this student.  This attribute it filled in by the
                    Students class once all students have been loaded.
        Methods:
            __init__():  Initialize the student data from a student survey
        """
        def __init__(self, filepath, section:str, modality:str, config_data:json, student_number:int):
            """

            :param filepath: the full path to the student survey Excel file to initialize from
            :param section: the section number of the course the student is enrolled in (expressed as a string)
            :param modality: the modality of the course the student is enrolled in ('campus'/'online')
            :param config_data: the contents of the configuration file expressed as a json object
            :param student_number: a unique identifier for the student (should be the index in containing collection)
            """
            self.name = None
            self.pos_students = []
            self.neg_students = []
            self.proficiencies = []
            self.preferred_times = []
            self.nda_response = None
            self.ipr_response = None
            self.section = section
            self.modality = modality
            self.id = student_number
            self.total_person_constraints = 0

            if filepath is None:
                # assign positive and negative affinity later.  Assign all other values now.
                self.name = get_random_student_name()
                self.pos_students = []
                self.neg_students = []
                max_academic = 0
                self.total_proficiency = 0
                for skill in config_data['proficiencies']:
                    if skill != 'Software Engineering':
                        academic = choice([0,0,0,0,0,0,1,1,2,2,2,2,3,3,4,4,5])
                        work = choice([0,0,0,0,0,0,0,0,0,1,1,2,2,3])
                        max_academic = max(academic,max_academic)
                        self.proficiencies.append({'category':skill,'academic':academic,
                                                   'professional':work,'score':academic + 2*work})
                        self.total_proficiency = self.total_proficiency + academic + 2*work
                academic = choice([1,2,4,5,max_academic,max_academic,max_academic,max_academic])
                work = choice([0, 0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 2, 2, 3])
                self.proficiencies.append({'category':'Software Engineering','academic':academic,
                                           'professional':work,'score':academic + 2*work})
                self.total_proficiency = self.total_proficiency + academic + 2 * work
                for i in range(2):
                    time1 = get_random_time_range()
                    time2 = get_random_time_range()
                    while time2 == time1:
                        time2 = get_random_time_range()
                    self.preferred_times.append(time1)
                    self.preferred_times.append(time2)
                self.nda_response = choice(['yes','yes','yes','yes','yes','no'])
                self.ipr_response = choice([self.nda_response,self.nda_response,self.nda_response,'yes','no'])
                self.section = section
                self.modality = modality
                self.id = student_number
                self.total_person_constraints = 0
            else:
                # attempt to open the Excel file associated with this student.  Warning filtering is turned on to avoid
                # issues associated with openpyxl not supporting data validation (e.g. drop-down lists)
                warnings.filterwarnings('ignore')
                wb = load_workbook(filename = filepath, data_only = True)
                warnings.resetwarnings()

                # attempt to find the worksheet
                ws = None
                for sheet in wb.worksheets:
                    if sheet['B1'].value is None or 'Your Name:' in sheet['B1'].value:
                        ws = sheet
                        break
                assert ws is not None, 'unable to find student survey data in '+filepath

                # fill in object data from the Excel spreadsheet forms
                # Student Name
                self.name = ws['C2'].value
                assert self.name is not None and self.name != '', 'student name missing in worksheet '+filepath

                # Students that the current student does not want on their team
                for ref in ['C4','C5','C6','C7']:
                    if ws[ref].value is not None and ws[ref].value != '':
                        self.neg_students.append(ws[ref].value)

                # Students that the current student wants on their team
                for ref in ['C9', 'C10', 'C11', 'C12']:
                    if ws[ref].value is not None and ws[ref].value != '':
                        self.pos_students.append(ws[ref].value)

                # proficiencies
                self.total_proficiency = 0
                for row in ['14','15','16','17','18','19','20','21']:
                    assert ws['B'+row].value is not None, 'missing value at cell B'+str(row)+' in worksheet '+filepath
                    assert ws['B'+row].value in config_data['proficiencies'],(
                            'unknown proficiency "'+ws['B'+row].value+'" in '+filepath)
                    self.proficiencies.append({
                        'category':ws['B'+row].value,
                        'academic':ws['C'+row].value,
                        'professional':ws['E'+row].value,
                        'score': max(ws['C'+row].value,2*ws['E'+row].value)
                    })
                    self.total_proficiency = self.total_proficiency + max(ws['C'+row].value,2*ws['E'+row].value)

                # preferred times
                self.preferred_times=[]
                for row in ['23','24','25','26']:
                    self.preferred_times.append(ws['C'+row].value)
                self.nda_response=ws['C28'].value.lower()
                self.ipr_response=ws['C30'].value.lower()

                # total person constraints
                self.total_person_constraints = 0
                wb.close()
        """
        ==================================== End Student Class ===========================================
        """

    def __init__(self, data_root, random=None):
        """
        Initialize the Students data structure.  If the optional parameter 'random' is provided, then a random
        population of students will be created.
        :param data_root: A path to the root of the folder structure that holds the config file and student surveys
        """
        self.items = []
        config_path = os.path.join(data_root,'config.json')
        with open(config_path, 'r') as file:
            config_data = json.load(file)

        print('Reading Student Data')
        if random is None:
            for course in config_data['courses']:
                print('   Course '+str(course['id']))
                path = str(os.path.join(data_root, str(course['id'])))
                for filename in os.listdir(path):
                    full_path = os.path.join(path, filename)
                    if os.path.isfile(full_path) and '.xlsx' in filename:
                        student = Students.Student(full_path,
                                                   str(course['section_number']),
                                                   course['modality'], config_data, len(self.items))
                        self.items.append(student)
        else:
            for course in config_data['courses']:
                student_names = []
                for student_count in range(randint(50,200)):
                    # create the new student
                    student = self.Student(None, course['section_number'], course['modality'], config_data, len(self.items))
                    # make sure there are no duplicate student names in the course - update if required
                    while student.name in student_names:
                        student.name = get_random_student_name()
                    student_names.append(student.name)
                    self.items.append(student)
                # now that the course roster is complete, go back and assign student affinities
                for student in self.items:
                    if choice([False,False,True]):
                        # assign negative affinity
                        for i in range(randint(3,4)):
                            name = choice(student_names)
                            if name == student.name:
                                continue
                            if name in student.neg_students:
                                continue
                            student.neg_students.append(name)
                    if choice([False,False,True]):
                        # assign negative affinity
                        for i in range(randint(3,4)):
                            name = choice(student_names)
                            if name == student.name:
                                continue
                            if name in student.pos_students:
                                continue
                            student.pos_students.append(name)

        print('Done. ' + str(len(self.items)) + ' students found.')

        print('Computing student-to-student affinity list', end='')
        # create the student to student affinity map.  the first index is the first student number, the second index
        # is the second student number.  The value will be 2 if both student want to be in the same team.  1 if only
        # 1 wants to be on the same team, 0 if neither care about being on the same team, or -1 if either does not want
        # to be on the same team (or cannot because they are in different sections)
        self.affinity = [[0 for _ in range(len(self.items))] for _ in range(len(self.items))]
        for s1_idx,s1 in enumerate(self.items):
            for s2_idx,s2 in enumerate(self.items):
                if s2_idx > s1_idx:
                    # the array is symmetric, so these values have already been calculated
                    continue
                if s1_idx == s2_idx:
                    # always prefer self in team
                    self.affinity[s1_idx][s2_idx] = 2
                    self.affinity[s2_idx][s1_idx] = 2
                    continue
                if s1.section != s2.section or s1.modality != s2.modality:
                    # students are in different sections
                    self.affinity[s1_idx][s2_idx] = -1
                    self.affinity[s2_idx][s1_idx] = -1
                    continue
                if s1.name in s2.neg_students or s2.name in s1.neg_students:
                    # one or the other student does not want to be in the same team
                    self.affinity[s1_idx][s2_idx] = -1
                    self.affinity[s2_idx][s1_idx] = -1
                    continue
                self.affinity[s1_idx][s2_idx] = 0
                self.affinity[s2_idx][s1_idx] = 0
                if s2.name in s1.pos_students:
                    # student 1 wants to be in the same team as student 2
                    self.affinity[s1_idx][s2_idx] = self.affinity[s1_idx][s2_idx]+1
                    self.affinity[s2_idx][s1_idx] = self.affinity[s2_idx][s1_idx]+1
                if s1.name in s2.pos_students:
                    # student 2 wants to be in the same team as student 1
                    self.affinity[s1_idx][s2_idx] = self.affinity[s1_idx][s2_idx]+1
                    self.affinity[s2_idx][s1_idx] = self.affinity[s2_idx][s1_idx]+1
        print(" - Done.")

        print('Computing student time affinity list', end='')
        # create the student to student time affinity map.  the first index is the first student number, the second index
        # is the second student number.  The value will be number of preferred work times that match between the
        # students.  If students are in different sections, -1.
        # to be on the same team (or cannot because they are in different sections)
        self.time_affinity = [[0 for _ in range(len(self.items))] for _ in range(len(self.items))]
        for s1_idx,s1 in enumerate(self.items):
            for s2_idx,s2 in enumerate(self.items):
                if s2_idx > s1_idx:
                    # the array is symmetric, so these values have already been calculated
                    continue
                if s1.section != s2.section or s1.modality != s2.modality:
                    # students are in different sections
                    self.time_affinity[s1_idx][s2_idx] = -1
                    self.time_affinity[s2_idx][s1_idx] = -1
                    continue
                self.time_affinity[s1_idx][s2_idx] = 0
                self.time_affinity[s2_idx][s1_idx] = 0
                for idx,time1 in enumerate(s1.preferred_times):
                    time2 = s2.preferred_times[idx]
                    if time1 == time2:
                        self.time_affinity[s1_idx][s2_idx] = self.time_affinity[s1_idx][s2_idx] + 1
                        self.time_affinity[s2_idx][s1_idx] = self.time_affinity[s2_idx][s1_idx] + 1
        print(" - Done.")

        # update student person constraint scores
        self.index_by_number_of_constraints = []
        for s1_idx,s1 in enumerate(self.items):
            for s2_idx,s2 in enumerate(self.items):
                if self.affinity[s1_idx][s2_idx] < 0 and s1.modality == s2.modality and s1.section == s2.section:
                    s1.total_person_constraints = s1.total_person_constraints + 1
            self.index_by_number_of_constraints.append((s1_idx,s1.total_person_constraints))
        self.index_by_number_of_constraints.sort(key = lambda item: item[1],reverse=True)

        # update student proficiency list
        self.index_by_proficiency = []
        for idx, student in enumerate(self.items):
            self.index_by_proficiency.append((idx, student.total_proficiency))
        self.index_by_proficiency.sort(key=lambda item: item[1], reverse=False)
        print(" - Done.")

        # create initial student team assignments
        print('Assigning teams based on student constraints only',end="")
        self.groups = []
        self.__create_initial_groups()
        print(' - Done.')

        # compute max nda/ipr project requirements based on student population
        print('Computing max IPR/NDA projects supported by student population',end="")
        self.ipr_tallies = []
        self.__compute_nda_and_ipr_requirements()
        print(' - Done.')

        # optimizing the list by student proficiency
        print('Optimizing teams by student proficiency')
        self.__optimize_groups_by_proficiency()
        print('Done.')

        # optimizing the list by student time preference
        print('Optimizing teams by student time preference')
        self.__optimize_groups_by_time_preference()
        print('Done.')

        # optimizing the list by student teammate preference
        print('Optimizing teams by teammate preference')
        self.__optimize_groups_by_time_preference()
        print('Done.')

        # compute skills vectors for student teams
        self.__compute_groups_skills_vectors()

    def __optimize_groups_by_proficiency(self):
        """
        when this functon is called, student groups should already have been formed, with the most negatively
        constrained students placed first, and the least negatively constrained students placed last.   The first groups
        in the list will have the most IPR-constraints.  The overall sorting of the list will be:
            Groups, ordered by modality and section, with most IPR constrained in each section first.  With a general
             trend to have the least skilled students on the first projects, and most skilled on the latter projects.
        """
        for i in range(len(self.items)):
            print("   pass "+str(i+1),end='')
            swaps = 0
            for group_idx, group1 in enumerate(self.groups):
                if group1['section_index'] == 0:
                    continue
                group2 = self.groups[group_idx-1]
                for idx, student_num in enumerate(group1['members']):
                    student1 = self.items[student_num]
                    for idx2, student_num2 in enumerate(group2['members']):
                        student2 = self.items[student_num2]
                        if self.__swap_on_proficiency(student1, student2, group1['members'], group2['members']):
                            # do the actual swap
                            x = group1['members'][idx]
                            group1['members'][idx] = group2['members'][idx2]
                            group2['members'][idx2] = x
                            swaps = swaps+1
                            break
            print(" - "+str(swaps)+" swaps")
            if swaps==0:
                break
        pass

    def __optimize_groups_by_teammate_preference(self):
        """
        This optimization should follow after group placement, optimization by proficiency and time.
        Since all other constraints cannot change when swaps are evaluated, not much change is expected.
        """
        for i in range(len(self.items)):
            print("   pass "+str(i+1),end='')
            swaps = 0
            # loop through each group
            for group_idx, group1 in enumerate(self.groups):
                # loop through each student in the group
                for idx1, student_num1 in enumerate(group1['members']):
                    student1 = self.items[student_num1]
                    # loop for possible student-student affinity (start with strongest)
                    for target in [2,1]:
                        # look for students with the matching affinity
                        for student_num2 in range(len(self.items)):
                            if self.affinity[student_num1][student_num2] != target:
                                continue
                            student2 = self.items[student_num2]
                            group2 = None
                            # get the group in which the student is placed
                            for group_iter in self.groups:
                                if student_num2 in group_iter['members']:
                                    group2 = group_iter
                                    break
                                if group2 is not None:
                                    break
                            assert group2 is not None, 'student number not found in set of student groups'
                            if self.__swap_on_teammate_preference(student1, student2, group1['members'], group2['members']):
                                # do the actual swap
                                x = group1['members'][student_num1]
                                group1['members'][student_num1] = group2['members'][student_num2]
                                group2['members'][student_num2] = x
                                swaps = swaps+1
                                break
            print(" - "+str(swaps)+" swaps")
            if swaps==0:
                break
        pass

    def __swap_on_proficiency(self, student1: Student, student2: Student, group1: list, group2: list) -> bool:
        """
        return true if student 1 has lower proficiencies than student 2 and swapping does not cause any other
        constraint issues.  Constraints to check:
        1. Students have the same IPR/NDA sensitivities
        2. Students have no negative affinity for the team members in the new team
        :param student1:
        :param student2:
        :param group1: a list of student indexes in the first group
        :param group2: a list of student indexes in the second group
        :return: True if the swap should be been made, otherwise, False
        """
        # skip other checks of student2 does not need to be swapped
        if student1.total_proficiency >= student2.total_proficiency:
            return False

        # go no further if students do not have the same IPR requirements
        if student1.ipr_response != student2.ipr_response:
            return False

        # go no further if students will accept IPR but have differing NDA requirements
        if student1.ipr_response == 'yes' and student1.nda_response != student2.nda_response:
            return False

        if self.__has_neg_affinity(student1.id, group2, student2.id):
            return False
        if self.__has_neg_affinity(student2.id, group1, student1.id):
            return False
        return True


    def __optimize_groups_by_time_preference(self):
        """
        when this functon is called, student groups should already have been formed and optimized for student
        proficiency.  This method will swap students if preferred work time can be improved without changing
        other optimization criteria.
        """
        for i in range(len(self.items)):
            print("   pass "+str(i+1),end='')
            swaps = 0
            for group_idx, group1 in enumerate(self.groups):
                if group1['section_index'] == 0:
                    continue
                group2 = self.groups[group_idx-1]
                for idx, student_num in enumerate(group1['members']):
                    student1 = self.items[student_num]
                    for idx2, student_num2 in enumerate(group2['members']):
                        student2 = self.items[student_num2]
                        if self.__swap_on_time(student1, student2, group1['members'], group2['members']):
                            # do the actual swap
                            x = group1['members'][idx]
                            group1['members'][idx] = group2['members'][idx2]
                            group2['members'][idx2] = x
                            swaps = swaps+1
                            break
            print(" - "+str(swaps)+" swaps")
            if swaps==0:
                break
        pass

    def __swap_on_teammate_preference(self, student1: Student, student2: Student, group1: list, group2: list) -> bool:
        """
        return true if swapping the students will result in a better teammate configuration for the teams.
        1. Students have the same IPR/NDA sensitivities
        2. Students have no negative affinity for the team members in the new team
        3. Students have the same proficiency
        4. Time preference optimization should not be impacted
        :param student1:
        :param student2:
        :param group1: a list of student indexes in the first group
        :param group2: a list of student indexes in the second group
        :return: True if the swap should be been made, otherwise, False
        """
        # skip other checks if student proficiency is not the same
        if student1.total_proficiency != student2.total_proficiency:
            return False

        # go no further if students do not have the same IPR requirements
        if student1.ipr_response != student2.ipr_response:
            return False

        # go no further if students will accept IPR but have differing NDA requirements
        if student1.ipr_response == 'yes' and student1.nda_response != student2.nda_response:
            return False

        # go no further if the swap causes student-student constraints to be broken
        if self.__has_neg_affinity(student1.id, group2, student2.id):
            return False
        if self.__has_neg_affinity(student2.id, group1, student1.id):
            return False

        # calculate the initial time scores
        initial_g1 = self.__compute_group_time_affinity(group1)
        initial_g2 = self.__compute_group_time_affinity(group2)

        # calculate the new time scores
        temp_group = group1[:]
        temp_group.remove(student1.id)
        temp_group.append(student2.id)
        new_g1 = self.__compute_group_time_affinity(temp_group)

        temp_group = group2[:]
        temp_group.remove(student2.id)
        temp_group.append(student1.id)
        new_g2 = self.__compute_group_time_affinity(group2)

        if new_g1!=initial_g1 and new_g2!=initial_g2:
            return False

        # calculate the initial teammate affinity scores
        initial_g1 = self.__compute_group_teammate_affinity(group1)
        initial_g2 = self.__compute_group_teammate_affinity(group2)

        # calculate the new teammate affinity scores
        temp_group = group1[:]
        temp_group.remove(student1.id)
        temp_group.append(student2.id)
        new_g1 = self.__compute_group_teammate_affinity(temp_group)

        temp_group = group2[:]
        temp_group.remove(student2.id)
        temp_group.append(student1.id)
        new_g2 = self.__compute_group_teammate_affinity(group2)

        if new_g1<initial_g1 or new_g2<initial_g2:
            return False

        if new_g1==initial_g1 and new_g2==initial_g2:
            return False

        return True

    def __swap_on_time(self, student1: Student, student2: Student, group1: list, group2: list) -> bool:
        """
        return true if swapping the students will result in a better working time matches for both teams.
        1. Students have the same IPR/NDA sensitivities
        2. Students have no negative affinity for the team members in the new team
        3. Students have the same proficiency
        :param student1:
        :param student2:
        :param group1: a list of student indexes in the first group
        :param group2: a list of student indexes in the second group
        :return: True if the swap should be been made, otherwise, False
        """
        # skip other checks if student proficiency is not the same
        if student1.total_proficiency != student2.total_proficiency:
            return False

        # go no further if students do not have the same IPR requirements
        if student1.ipr_response != student2.ipr_response:
            return False

        # go no further if students will accept IPR but have differing NDA requirements
        if student1.ipr_response == 'yes' and student1.nda_response != student2.nda_response:
            return False

        # go no further if the swap causes student-student constraints to be broken
        if self.__has_neg_affinity(student1.id, group2, student2.id):
            return False
        if self.__has_neg_affinity(student2.id, group1, student1.id):
            return False

        # calculate the initial time scores
        initial_g1 = self.__compute_group_time_affinity(group1)
        initial_g2 = self.__compute_group_time_affinity(group2)

        # calculate the new time scores
        temp_group = group1[:]
        temp_group.remove(student1.id)
        temp_group.append(student2.id)
        new_g1 = self.__compute_group_time_affinity(temp_group)

        temp_group = group2[:]
        temp_group.remove(student2.id)
        temp_group.append(student1.id)
        new_g2 = self.__compute_group_time_affinity(group2)

        if new_g1<initial_g1 or new_g2<initial_g2:
            return False

        if new_g1==initial_g1 and new_g2==initial_g2:
            return False

        return True

    def __compute_group_time_affinity(self, group:list)->int:
        """
        compute the sum of the time affinities for each member of the group for all the other members
        :param group:
        :return:  The sum of the time affinities
        """
        result = 0
        for idx1 in group:
            for idx2 in group:
                if idx1==idx2:
                    continue
                result = result + self.time_affinity[idx1][idx2]
        return result

    def __compute_group_teammate_affinity(self, group:list)->int:
        """
        compute the sum of the teammate affinities for each member of the group for all the other members
        :param group:
        :return:  The sum of the time affinities
        """
        result = 0
        for idx1 in group:
            for idx2 in group:
                if idx1==idx2:
                    continue
                result = result + self.affinity[idx1][idx2]
        return result

    def __has_neg_affinity(self, idx:int, group:list, ignore_idx=None)->bool:
        """
        return true if there is negative affinity between the proposed team member and the group
        :param ignore_idx: a team member index in the current group that should be ignored if encountered
        :param idx: index of student to check against the current group members
        :param group: the group to evaluate against
        :return: true if there is a conflict
        """
        # check for negative affinity for student 2 in group 1
        for student_num in group:
            if ignore_idx is not None and ignore_idx == student_num:
                continue
            if self.affinity[student_num][idx] < 0:
                return True
        return False

    def __create_initial_groups(self):
        """
        assign students to mock teams based on whether they will sign NDA and IPR agreements.  The algorithm is as follows
        For each student that has IPR restrictions (in order of most constrained to least):
            For each group created:
                Determine if student has non-negative affinity for all other members of the group, of so:
                    place the student in the group and loop for the next student
            if no fitting group is found, create a new group and place the student in it.
        The number of groups at this point is the number of projects that may have IPR restrictions.
        For each student that has NPR and not IPR restrictions (in order of most constrained to least):
            For each group created:
                Determine if student has non-negative affinity for all other members of the group, of so:
                    place the student in the group and loop for the next student
            if no fitting group is found, create a new group and place the student in it.
        The number of groups at this point minus the number of IPR groups is the number of projects that may have
        NPR only restrictions.
        For each student that has no NPR or IPR restrictions (in order of most constrained to least):
            For each group created:
                Determine if student has non-negative affinity for all other members of the group, of so:
                    place the student in the group and loop for the next student
            if no fitting group is found, create a new group and place the student in it.
        """
        groups_of_four = {}
        for student in self.items:
            key = student.modality+str(student.section)
            if key in groups_of_four.keys():
                groups_of_four[key] = groups_of_four[key] + 1
            else:
                # this key has not been found before
                groups_of_four[key] = 1
        for key in groups_of_four.keys():
            groups_of_four[key] = (5 - groups_of_four[key] % 5)%5

        # first loop for students who will not sign IPR (with or without NDA)
        group_count_by_section = {}
        for idx, _ in self.index_by_number_of_constraints:
            student = self.items[idx]
            if student.ipr_response == 'yes':
                # student will sign an ipr agreement
                continue
            placed = False
            for group_idx,group in enumerate(self.groups):
                group_member_limit = 5
                if group['section_index'] < groups_of_four[student.modality+str(student.section)]:
                    group_member_limit = 4
                if len(group['members']) >= group_member_limit:
                    # group is full
                    continue
                if not self.__has_neg_affinity(idx, group['members']):
                    # student fits in the group
                    group['members'].append(idx)
                    placed = True
                    break
            if placed is not True:
                new_group = {'members': [idx], 'section': student.section, 'modality': student.modality,
                             'no_ipr': True}
                key = student.modality + str(student.section)
                if key not in group_count_by_section.keys():
                    group_count_by_section[key] = 0
                new_group['section_index'] = group_count_by_section[key]
                self.groups.append(new_group)
                group_count_by_section[key] = group_count_by_section[key] + 1
        # second loop for students who will not sign NDA
        for idx, _ in self.index_by_number_of_constraints:
            student = self.items[idx]
            if student.ipr_response == 'no':
                # skip students who will not sign an IPR (already placed)
                continue
            if student.nda_response == 'yes':
                # skip students who will sign an NDA
                continue
            placed = False
            for group_idx,group in enumerate(self.groups):
                group_member_limit = 5
                if group['section_index'] < groups_of_four[student.modality+str(student.section)]:
                    group_member_limit = 4
                if len(group['members']) >= group_member_limit:
                    # group is full
                    continue
                # only consider groups that have students that will sign IPR agreements but not NDA
                if 'no_nda' not in group.keys():
                    continue
                if not self.__has_neg_affinity(idx, group['members']):
                    # student fits in the group
                    group['members'].append(idx)
                    placed = True
                    break
            if placed is not True:
                new_group = {'members': [idx], 'section': student.section, 'modality': student.modality,
                             'no_nda': True}
                key = student.modality + str(student.section)
                if key not in group_count_by_section.keys():
                    group_count_by_section[key] = 0
                new_group['section_index'] = group_count_by_section[key]
                self.groups.append(new_group)
                group_count_by_section[key] = group_count_by_section[key] + 1
        # third loop for students who are good signing both NDA and IPR
        for idx, _ in self.index_by_number_of_constraints:
            student = self.items[idx]
            if student.ipr_response == 'no':
                # skip students who will not sign an IPR (already placed)
                continue
            if student.nda_response == 'no':
                # skip students who will not sign an NDA
                continue
            placed = False
            for group_idx, group in enumerate(self.groups):
                group_member_limit = 5
                if group['section_index'] < groups_of_four[student.modality+str(student.section)]:
                    group_member_limit = 4
                if len(group['members']) >= group_member_limit:
                    # group is full
                    continue
                if not self.__has_neg_affinity(idx, group['members']):
                    # student fits in the group
                    group['members'].append(idx)
                    placed = True
                    break
            if placed is not True:
                new_group = {'members': [idx], 'section': student.section, 'modality': student.modality}
                key = student.modality + str(student.section)
                if key not in group_count_by_section.keys():
                    group_count_by_section[key] = 0
                new_group['section_index'] = group_count_by_section[key]
                self.groups.append(new_group)
                group_count_by_section[key] = group_count_by_section[key] + 1

    def __compute_nda_and_ipr_requirements(self):
        """
        assign students to mock teams based on whether they will sign NDA and IPR agreements.  The algorithm is as follows
        For each student that has IPR restrictions:
            For each group created:
                Determine if student has non-negative affinity for all other members of the group, of so:
                    place the student in the group and loop for the next student
            if no fitting group is found, create a new group and place the student in it.
        The number of groups at this point is the number of projects that may have IPR restrictions.
        For each student that has NPR and not IPR restrictions:
            For each group created:
                Determine if student has non-negative affinity for all other members of the group, of so:
                    place the student in the group and loop for the next student
            if no fitting group is found, create a new group and place the student in it.
        The number of groups at this point minus the number of IPR groups is the number of projects that may have
        NPR only restrictions.
        For each student that has no NPR or IPR restrictions:
            For each group created:
                Determine if student has non-negative affinity for all other members of the group, of so:
                    place the student in the group and loop for the next student
            if no fitting group is found, create a new group and place the student in it.

        :return: a list of tuples where with the following keys:
            "course_id":  The id for the particular course
            "course_modality": The modality for the particular course
            "total_projects_required":  (int) the total number of projects required
            "non_ipr_projects": (int) the maximum number of projects that must have neither IPR nor NDA required
            "non_nda_projects": (int) the maximum number of additional that must have no NDA required
            "non_ipr_students": (int) the total number of students that will not sign an IPR (with or without NDA)
            "non_nda_students": (int) the number of students that will not sign an NDA (without IPR)
            "accept_none: (int) the number of projects that accept no ipr constraints
            "accept_any_project: (int) the number of projects that accept any ipr constraints
            "accept_ipr_or_none" (int) the number of projects that accept either ipr or unconstrained projects
            "accept_nda_or_none" (int) the number of projects that accept either nda or unconstrained projects
            "total_students"
        """
        for group in self.groups:
            added = False
            for result in self.ipr_tallies:
                if result['modality'] == group['modality'] and result['section'] == group['section']:
                    result["total_projects_required"] = result["total_projects_required"] + 1
                    if 'no_ipr' in group.keys():
                        result["non_ipr_projects"] = result["non_ipr_projects"] + 1
                    if 'no_nda' in group.keys():
                        result["non_nda_projects"] = result["non_nda_projects"] + 1
                    added = True
                    break
            if added:
                continue
            result = {
                'modality': group['modality'],'section': group['section'],'total_projects_required': 1,
                'non_nda_projects': 0,'non_ipr_projects': 0,
                'total_students': 0,'non_nda_students': 0,'non_ipr_students': 0,
                'accept_none': 0,'accept_any': 0,'accept_ipr_or_none': 0,'accept_nda_or_none': 0
            }
            if 'no_ipr' in group.keys():
                result["non_ipr_projects"] = result["non_ipr_projects"] + 1
            if 'no_nda' in group.keys():
                result["non_nda_projects"] = result["non_nda_projects"] + 1
            self.ipr_tallies.append(result)

        # add student statistics
        for group in self.groups:
            accept_ipr = True
            accept_nda = True
            for result in self.ipr_tallies:
                if result['modality'] == group['modality'] and result['section'] == group['section']:
                    for s1 in group['members']:
                        student = self.items[s1]
                        result["total_students"] = result["total_students"] + 1
                        if student.ipr_response == 'no' and student.nda_response == 'no':
                            result["non_ipr_students"] = result["non_ipr_students"] + 1
                            accept_nda = False
                            accept_ipr = False
                        if student.ipr_response == 'no' and student.nda_response == 'yes':
                            result["non_ipr_students"] = result["non_ipr_students"] + 1
                            accept_ipr = False
                        if  student.ipr_response == 'yes' and student.nda_response =='no':
                            result["non_nda_students"] = result["non_nda_students"] + 1
                            accept_nda = False
                    if not accept_nda and not accept_ipr:
                        result["accept_none"] = result["accept_none"] + 1
                    if accept_nda and not accept_ipr:
                        result["accept_nda_or_none"] = result["accept_nda_or_none"] + 1
                    if not accept_nda and accept_ipr:
                        result["accept_ipr_or_none"] = result["accept_ipr_or_none"] + 1
                    if accept_nda and accept_ipr:
                        result["accept_any"] = result["accept_any"] + 1

    def get_group_ipr_restrictions(self,group_index):
        """
        return a tuple that indicates what restrictions this group has for project assignment.
        :param group_index: the index of the group to check
        :return: a tuple where the first element is true/false based on whether NDA assignments can be made to this
                 group.  the second element indicates true/false based on if a project with IPR can be assigned
                 to this project
        """
        accept_ipr = True
        accept_nda = True
        group = self.groups[group_index]
        # noinspection PyTypeChecker
        for s1 in group['members']:
            student = self.items[s1]
            if student.ipr_response == 'no':
                accept_ipr = False
            if student.nda_response == 'no':
                accept_nda = False
        return accept_nda, accept_ipr

    def __compute_groups_skills_vectors(self):
        """
        This will populate the skills vectors for each project.  Groups should already be assigned before this is called
        """
        for group in self.groups:
            result = {}
            for member_id in group['members']:
                student = self.items[member_id]
                for skill in student.proficiencies:
                    category = skill['category']
                    if category not in result:
                        result[category] = 0
                    # truncate the max score per student at 10 - strong student with project experience in/out of school
                    # values are normalized so that the maximum value that a team of 5 can achieve is 1.00
                    result[category] = result[category] + min(10, skill['score'])/50
            group['skills_vector'] = result

if __name__ == "__main__":
    students = Students('.\\sample_data',random=True)
    reqs = students.ipr_tallies
    print('exiting test')