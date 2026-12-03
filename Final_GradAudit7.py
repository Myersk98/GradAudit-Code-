import io
import re
import hashlib
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set, Tuple

import pandas as pd
import streamlit as st
import openpyxl


def normalize_code(code: object) -> str:
    """Normalizes course codes by removing spaces, hyphens, and section numbers."""
    if pd.isna(code):
        return ""
    c = str(code).strip().upper()
    # Strip trailing two-digit section numbers like ' 01' or ' 02'
    c = re.sub(r"\s+\d{2}$", "", c)
    return re.sub(r"[\s\-_]+", "", c)


@dataclass
class CourseEntry:
    code: str
    title: str
    credits: float
    grade: str   # e.g., 'A', 'B+', 'P', or 'IP' for In Progress
    status: str  # 'Completed' or 'In Progress'


@dataclass
class CurriculumCourse:
    code: str
    title: str
    credits: float
    category: str
    is_required: bool
    substitutions: List[str] = field(default_factory=list)


@dataclass
class RequirementSection:
    name: str
    is_required_type: bool  # True: each course in this section is required; False: elective/optional pool
    credits_needed: float
    courses: List[CurriculumCourse] = field(default_factory=list)



def is_thesis_related(text: str) -> bool:
    """Checks if a section or course name indicates a thesis, capstone, or project."""
    t = text.lower()
    return any(w in t for w in ["thesis", "capstone", "dissertation", "culminating project"])


def is_elective_related(text: str) -> bool:
    """Checks if a section or course indicates an elective or optional pool."""
    t = text.lower()
    return any(w in t for w in ["elective", "optional", "pool", "choice", "non-thesis", "nonthesis"])

class DegreeAuditor:
    GRADE_POINTS = {
        "A+": 4.0, "A": 4.0, "A-": 3.7,
        "B+": 3.3, "B": 3.0, "B-": 2.7,
        "C+": 2.3, "C": 2.0, "C-": 1.7,
        "D+": 1.3, "D": 1.0, "D-": 0.7,
        "F": 0.0,
    }
    NON_EARNED_GRADES = {"F", "W", "WF", "NP", "U", "NC"}
    IN_PROGRESS_GRADES = {"IP", "IN PROGRESS", "CURRENT", "ENROLLED"}

    @staticmethod
    def is_c_grade(grade: str) -> bool:
        return grade.strip().upper() in {"C+", "C", "C-"}

    @staticmethod
    def is_d_grade(grade: str) -> bool:
        return grade.strip().upper() in {"D+", "D", "D-"}

    @staticmethod
    def is_f_grade(grade: str) -> bool:
        return grade.strip().upper() in {"F", "W", "WF", "NP", "U", "NC"}

    def __init__(
        self,
        major: str,
        total_required_credits: float,
        min_gpa: float,
        sections: List[RequirementSection],
        substitutions: Optional[Dict[str, List[str]]] = None,
        thesis_elective_equivalent: bool = True,
        max_allowed_c: int = 2,
    ):
        self.major = major
        self.total_required_credits = total_required_credits
        # Graduate policy: Cumulative GPA cannot fall under 3.0 to be eligible
        self.min_gpa = max(3.0, float(min_gpa))
        self.sections = sections
        self.substitutions = substitutions or {}
        self.thesis_elective_equivalent = thesis_elective_equivalent
        # Graduate policy: Graduate student can receive up to 2 'C' grades
        self.max_allowed_c = max_allowed_c

    def calculate_gpa(self, courses: List[CourseEntry]) -> float:
        total_points = 0.0
        graded_credits = 0.0
        for c in courses:
            grade_upper = c.grade.strip().upper()
            if c.status == "Completed" and grade_upper in self.GRADE_POINTS:
                total_points += self.GRADE_POINTS[grade_upper] * c.credits
                graded_credits += c.credits
        return round(total_points / graded_credits, 2) if graded_credits > 0 else 0.0

    def audit_student(
        self,
        student_name: str,
        student_id: str,
        courses: List[CourseEntry],
        student_major: Optional[str] = None,
    ) -> Dict:
        major_display = (
            student_major.strip()
            if student_major and student_major.strip()
            else self.major
        )

        completed_all = [c for c in courses if c.status == "Completed"]
        in_progress = [
            c for c in courses
            if c.status == "In Progress" or c.grade.strip().upper() in self.IN_PROGRESS_GRADES
        ]

        # Categorize completed coursework by letter grade policy:
        passing_completed: List[CourseEntry] = []
        c_completed: List[CourseEntry] = []
        d_completed: List[CourseEntry] = []
        f_completed: List[CourseEntry] = []

        for c in completed_all:
            g = c.grade.strip().upper()
            if self.is_f_grade(g):
                f_completed.append(c)
            elif self.is_d_grade(g):
                d_completed.append(c)
            elif self.is_c_grade(g):
                c_completed.append(c)
            else:
                passing_completed.append(c)

        # Graduate policy: Graduate students can receive up to 2 'C' grades (C+, C, C-)
        allowed_c_courses: List[CourseEntry] = c_completed[:self.max_allowed_c]
        excess_c_courses: List[CourseEntry] = c_completed[self.max_allowed_c:]
        allowed_c_ids: Set[int] = {id(c) for c in allowed_c_courses}

        # Degree earned completed credits = Passing (A, B) + allowed C's (up to 2)
        # All 'D' grades, 'F' grades, and excess 'C' grades (3rd+) earn 0 credits toward graduation
        degree_completed_courses: List[CourseEntry] = passing_completed + allowed_c_courses
        credits_taken = sum(c.credits for c in degree_completed_courses)
        credits_currently_taken = sum(c.credits for c in in_progress)
        gpa = self.calculate_gpa(courses)

        # Check retake resolution:
        passed_codes = {normalize_code(c.code) for c in (passing_completed + in_progress)}
        for c_pass in allowed_c_courses:
            passed_codes.add(normalize_code(c_pass.code))

        unretaken_d_courses: List[CourseEntry] = []
        for d_c in d_completed:
            norm_code = normalize_code(d_c.code)
            if norm_code not in passed_codes:
                unretaken_d_courses.append(d_c)

        unretaken_excess_c_courses: List[CourseEntry] = []
        for c_c in excess_c_courses:
            norm_code = normalize_code(c_c.code)
            if norm_code not in passed_codes:
                unretaken_excess_c_courses.append(c_c)

        # Only degree-eligible coursework can satisfy requirements:
        valid_taken_list = degree_completed_courses + in_progress
        valid_taken_map: Dict[str, CourseEntry] = {}
        for c in valid_taken_list:
            norm_code = normalize_code(c.code)
            valid_taken_map[norm_code] = c

        used_courses: Set[str] = set()
        applied_subs: List[str] = []
        course_audit_notes: Dict[int, str] = {}
        missing_mandatory_courses: List[str] = []

        section_summary_rows: List[Dict] = []
        core_fulfillment_rows: List[Dict] = []
        all_sections_satisfied = True

        # Group sections to handle Thesis vs. Electives Equivalence (Either/Or Track)
        if self.thesis_elective_equivalent:
            mandatory_core_sections: List[RequirementSection] = []
            elective_sections: List[RequirementSection] = []
            thesis_sections: List[RequirementSection] = []
            other_sections: List[RequirementSection] = []

            for sec in self.sections:
                if is_thesis_related(sec.name):
                    thesis_sections.append(sec)
                elif is_elective_related(sec.name) or not sec.is_required_type:
                    elective_sections.append(sec)
                elif sec.is_required_type:
                    mandatory_core_sections.append(sec)
                else:
                    other_sections.append(sec)

            # 1. Process Mandatory Core Sections
            for sec in mandatory_core_sections:
                sec_name = sec.name
                sec_credits_needed = sec.credits_needed
                sec_credits_earned = 0.0
                sec_missing: List[str] = []

                for c_req in sec.courses:
                    req_norm = normalize_code(c_req.code)
                    if req_norm in valid_taken_map and req_norm not in used_courses:
                        matched = valid_taken_map[req_norm]
                        used_courses.add(req_norm)
                        sec_credits_earned += matched.credits
                        note = f"Satisfies Core: {c_req.code}"
                        if id(matched) in allowed_c_ids:
                            note += " (Allowed 'C' Grade)"
                        course_audit_notes[id(matched)] = note
                        core_fulfillment_rows.append({
                            "Required Class": c_req.code,
                            "Category / Section": sec_name,
                            "Status": "Satisfied" if matched.status == "Completed" else "In Progress",
                            "Matched Course": f"{matched.code} - {matched.title}" if matched.title else matched.code,
                            "Credit Hours": f"{matched.credits:.1f}",
                            "Grade": matched.grade,
                        })
                    else:
                        subs = self.substitutions.get(c_req.code, []) + c_req.substitutions
                        matched_sub = None
                        for sub_code in subs:
                            sub_norm = normalize_code(sub_code)
                            if sub_norm in valid_taken_map and sub_norm not in used_courses:
                                matched_sub = valid_taken_map[sub_norm]
                                used_courses.add(sub_norm)
                                applied_subs.append(f"{c_req.code} substituted by {matched_sub.code}")
                                break

                        if matched_sub:
                            sec_credits_earned += matched_sub.credits
                            note = f"Substituted for Core: {c_req.code}"
                            if id(matched_sub) in allowed_c_ids:
                                note += " (Allowed 'C' Grade)"
                            course_audit_notes[id(matched_sub)] = note
                            core_fulfillment_rows.append({
                                "Required Class": c_req.code,
                                "Category / Section": sec_name,
                                "Status": "Substituted (Completed)" if matched_sub.status == "Completed" else "Substituted (In Progress)",
                                "Matched Course": f"{matched_sub.code} - {matched_sub.title}" if matched_sub.title else matched_sub.code,
                                "Credit Hours": f"{matched_sub.credits:.1f}",
                                "Grade": matched_sub.grade,
                            })
                        else:
                            missing_mandatory_courses.append(c_req.code)
                            sec_missing.append(c_req.code)
                            core_fulfillment_rows.append({
                                "Required Class": c_req.code,
                                "Category / Section": sec_name,
                                "Status": "Missing / Unmet",
                                "Matched Course": "—",
                                "Credit Hours": "—",
                                "Grade": "—",
                            })

                is_sec_met = len(sec_missing) == 0 and (
                    sec_credits_needed == 0 or sec_credits_earned >= sec_credits_needed
                )
                if not is_sec_met:
                    all_sections_satisfied = False

                sec_status_str = (
                    "Satisfied" if is_sec_met else f"Missing: {', '.join(sec_missing)}"
                )
                section_summary_rows.append({
                    "Section / Category": sec_name,
                    "Requirement Type": "Required (All Mandatory)",
                    "Credits Needed": f"{sec_credits_needed:.1f}" if sec_credits_needed > 0 else f"{sum(c.credits for c in sec.courses):.1f}",
                    "Credits Earned": f"{sec_credits_earned:.1f}",
                    "Fulfillment Status": sec_status_str,
                })

            # 2. Process Electives vs. Thesis (Either/Or Track Equivalence)
            remaining_courses = [c for c in valid_taken_list if normalize_code(c.code) not in used_courses]

            taken_thesis_courses = [
                c for c in remaining_courses
                if is_thesis_related(c.code) or is_thesis_related(c.title) or any(
                    normalize_code(c.code) == normalize_code(tc.code)
                    for t_sec in thesis_sections for tc in t_sec.courses
                )
            ]
            taken_elective_courses = [c for c in remaining_courses if c not in taken_thesis_courses]

            thesis_credits_earned = sum(c.credits for c in taken_thesis_courses)
            elective_credits_earned = sum(c.credits for c in taken_elective_courses)

            elective_credits_needed = sum(s.credits_needed for s in elective_sections) if elective_sections else 6.0
            thesis_credits_needed = sum(s.credits_needed for s in thesis_sections) if thesis_sections else elective_credits_needed

            if elective_credits_needed == 0 and thesis_credits_needed > 0:
                elective_credits_needed = thesis_credits_needed
            elif thesis_credits_needed == 0 and elective_credits_needed > 0:
                thesis_credits_needed = elective_credits_needed
            elif elective_credits_needed == 0 and thesis_credits_needed == 0:
                elective_credits_needed = 6.0
                thesis_credits_needed = 6.0

            has_met_thesis = (thesis_credits_earned >= thesis_credits_needed) and (thesis_credits_earned > 0)
            has_met_electives = (elective_credits_earned >= elective_credits_needed) and (elective_credits_earned > 0)

            if has_met_thesis:
                for c in taken_thesis_courses:
                    used_courses.add(normalize_code(c.code))
                    course_audit_notes[id(c)] = "Satisfies Thesis Option (Equivalent to Electives)"
                for c in taken_elective_courses:
                    note = "Additional Elective Course"
                    if id(c) in allowed_c_ids:
                        note += " (Allowed 'C' Grade)"
                    course_audit_notes[id(c)] = note
            elif has_met_electives:
                for c in taken_elective_courses:
                    used_courses.add(normalize_code(c.code))
                    note = "Satisfies Electives Option (Non-Thesis Option)"
                    if id(c) in allowed_c_ids:
                        note += " (Allowed 'C' Grade)"
                    course_audit_notes[id(c)] = note
                for c in taken_thesis_courses:
                    course_audit_notes[id(c)] = "Additional Academic Project"
            else:
                all_sections_satisfied = False
                for c in taken_elective_courses:
                    used_courses.add(normalize_code(c.code))
                    note = "Elective Course"
                    if id(c) in allowed_c_ids:
                        note += " (Allowed 'C' Grade)"
                    course_audit_notes[id(c)] = note
                for c in taken_thesis_courses:
                    used_courses.add(normalize_code(c.code))
                    course_audit_notes[id(c)] = "Thesis Course (Partial)"

            if elective_sections and thesis_sections:
                if has_met_thesis:
                    elec_status = "Satisfied (Waived via Thesis Option)"
                    thesis_status = "Satisfied"
                elif has_met_electives:
                    elec_status = "Satisfied"
                    thesis_status = "Satisfied (Waived via Electives Option)"
                else:
                    elec_status = f"Needs {elective_credits_needed - elective_credits_earned:.1f} more credit(s) (OR Thesis)"
                    thesis_status = f"Needs {thesis_credits_needed - thesis_credits_earned:.1f} more credit(s) (OR Electives)"

                for sec in elective_sections:
                    section_summary_rows.append({
                        "Section / Category": sec.name,
                        "Requirement Type": "Either Electives OR Thesis Option",
                        "Credits Needed": f"{sec.credits_needed:.1f}",
                        "Credits Earned": f"{elective_credits_earned:.1f}",
                        "Fulfillment Status": elec_status,
                    })
                for sec in thesis_sections:
                    section_summary_rows.append({
                        "Section / Category": sec.name,
                        "Requirement Type": "Either Electives OR Thesis Option",
                        "Credits Needed": f"{sec.credits_needed:.1f}",
                        "Credits Earned": f"{thesis_credits_earned:.1f}",
                        "Fulfillment Status": thesis_status,
                    })
            elif elective_sections and not thesis_sections:
                if has_met_thesis:
                    status_str = f"Satisfied (via Thesis Option: {thesis_credits_earned:.1f} cr)"
                elif has_met_electives:
                    status_str = "Satisfied"
                else:
                    status_str = f"Needs {elective_credits_needed - elective_credits_earned:.1f} more credit(s) (OR Thesis)"

                for sec in elective_sections:
                    section_summary_rows.append({
                        "Section / Category": sec.name,
                        "Requirement Type": "Electives (or Thesis Option)",
                        "Credits Needed": f"{sec.credits_needed:.1f}",
                        "Credits Earned": f"{elective_credits_earned + (thesis_credits_earned if has_met_thesis else 0):.1f}",
                        "Fulfillment Status": status_str,
                    })
            elif thesis_sections and not elective_sections:
                if has_met_thesis:
                    status_str = "Satisfied"
                elif has_met_electives:
                    status_str = f"Satisfied (via Electives Option: {elective_credits_earned:.1f} cr)"
                else:
                    status_str = f"Needs Thesis ({thesis_credits_needed:.1f} cr) OR Electives ({elective_credits_needed:.1f} cr)"

                for sec in thesis_sections:
                    section_summary_rows.append({
                        "Section / Category": sec.name,
                        "Requirement Type": "Thesis (or Electives Option)",
                        "Credits Needed": f"{sec.credits_needed:.1f}",
                        "Credits Earned": f"{thesis_credits_earned + (elective_credits_earned if has_met_electives else 0):.1f}",
                        "Fulfillment Status": status_str,
                    })

            # 3. Process Any Other Sections
            for sec in other_sections:
                sec_name = sec.name
                sec_credits_needed = sec.credits_needed
                sec_credits_earned = 0.0
                pool_norms = {normalize_code(c.code): c for c in sec.courses}
                for c in valid_taken_list:
                    c_norm = normalize_code(c.code)
                    if c_norm not in used_courses:
                        if (not pool_norms) or (c_norm in pool_norms):
                            used_courses.add(c_norm)
                            sec_credits_earned += c.credits
                            note = f"Satisfies {sec_name}"
                            if id(c) in allowed_c_ids:
                                note += " (Allowed 'C' Grade)"
                            course_audit_notes[id(c)] = note

                is_sec_met = (sec_credits_earned >= sec_credits_needed if sec_credits_needed > 0 else True)
                if not is_sec_met:
                    all_sections_satisfied = False

                section_summary_rows.append({
                    "Section / Category": sec_name,
                    "Requirement Type": "Optional Pool",
                    "Credits Needed": f"{sec_credits_needed:.1f}",
                    "Credits Earned": f"{sec_credits_earned:.1f}",
                    "Fulfillment Status": "Satisfied" if is_sec_met else f"Needs {sec_credits_needed - sec_credits_earned:.1f} more credit(s)",
                })
        else:
            for sec in self.sections:
                sec_name = sec.name
                sec_credits_needed = sec.credits_needed
                sec_credits_earned = 0.0
                sec_missing = []

                if sec.is_required_type:
                    for c_req in sec.courses:
                        req_norm = normalize_code(c_req.code)
                        if req_norm in valid_taken_map and req_norm not in used_courses:
                            matched = valid_taken_map[req_norm]
                            used_courses.add(req_norm)
                            sec_credits_earned += matched.credits
                            note = f"Satisfies Core: {c_req.code}"
                            if id(matched) in allowed_c_ids:
                                note += " (Allowed 'C' Grade)"
                            course_audit_notes[id(matched)] = note
                            core_fulfillment_rows.append({
                                "Required Class": c_req.code,
                                "Category / Section": sec_name,
                                "Status": "Satisfied" if matched.status == "Completed" else "In Progress",
                                "Matched Course": f"{matched.code} - {matched.title}" if matched.title else matched.code,
                                "Credit Hours": f"{matched.credits:.1f}",
                                "Grade": matched.grade,
                            })
                        else:
                            subs = self.substitutions.get(c_req.code, []) + c_req.substitutions
                            matched_sub = None
                            for sub_code in subs:
                                sub_norm = normalize_code(sub_code)
                                if sub_norm in valid_taken_map and sub_norm not in used_courses:
                                    matched_sub = valid_taken_map[sub_norm]
                                    used_courses.add(sub_norm)
                                    applied_subs.append(f"{c_req.code} substituted by {matched_sub.code}")
                                    break

                            if matched_sub:
                                sec_credits_earned += matched_sub.credits
                                note = f"Substituted for Core: {c_req.code}"
                                if id(matched_sub) in allowed_c_ids:
                                    note += " (Allowed 'C' Grade)"
                                course_audit_notes[id(matched_sub)] = note
                                core_fulfillment_rows.append({
                                    "Required Class": c_req.code,
                                    "Category / Section": sec_name,
                                    "Status": "Substituted (Completed)" if matched_sub.status == "Completed" else "Substituted (In Progress)",
                                    "Matched Course": f"{matched_sub.code} - {matched_sub.title}" if matched_sub.title else matched_sub.code,
                                    "Credit Hours": f"{matched_sub.credits:.1f}",
                                    "Grade": matched_sub.grade,
                                })
                            else:
                                missing_mandatory_courses.append(c_req.code)
                                sec_missing.append(c_req.code)
                                core_fulfillment_rows.append({
                                    "Required Class": c_req.code,
                                    "Category / Section": sec_name,
                                    "Status": "Missing / Unmet",
                                    "Matched Course": "—",
                                    "Credit Hours": "—",
                                    "Grade": "—",
                                })

                    is_sec_met = len(sec_missing) == 0 and (sec_credits_needed == 0 or sec_credits_earned >= sec_credits_needed)
                    if not is_sec_met:
                        all_sections_satisfied = False

                    section_summary_rows.append({
                        "Section / Category": sec_name,
                        "Requirement Type": "Required (All Mandatory)",
                        "Credits Needed": f"{sec_credits_needed:.1f}" if sec_credits_needed > 0 else f"{sum(c.credits for c in sec.courses):.1f}",
                        "Credits Earned": f"{sec_credits_earned:.1f}",
                        "Fulfillment Status": "Satisfied" if is_sec_met else f"Missing: {', '.join(sec_missing)}",
                    })
                else:
                    pool_norms = {normalize_code(c.code): c for c in sec.courses}
                    for c in valid_taken_list:
                        c_norm = normalize_code(c.code)
                        if c_norm not in used_courses:
                            if (not pool_norms) or (c_norm in pool_norms):
                                used_courses.add(c_norm)
                                sec_credits_earned += c.credits
                                note = f"Satisfies {sec_name}"
                                if id(c) in allowed_c_ids:
                                    note += " (Allowed 'C' Grade)"
                                course_audit_notes[id(c)] = note

                    is_sec_met = (sec_credits_earned >= sec_credits_needed if sec_credits_needed > 0 else True)
                    if not is_sec_met:
                        all_sections_satisfied = False

                    section_summary_rows.append({
                        "Section / Category": sec_name,
                        "Requirement Type": "Optional / Elective Pool",
                        "Credits Needed": f"{sec_credits_needed:.1f}",
                        "Credits Earned": f"{sec_credits_earned:.1f}",
                        "Fulfillment Status": "Satisfied" if is_sec_met else f"Needs {sec_credits_needed - sec_credits_earned:.1f} more credit(s)",
                    })

        # Set audit requirement roles for D, F, excess C, and retaken courses:
        for d_c in d_completed:
            norm_d = normalize_code(d_c.code)
            if norm_d in passed_codes:
                course_audit_notes[id(d_c)] = f"Grade '{d_c.grade}' (Retaken / In Progress with Passing Grade)"
            else:
                course_audit_notes[id(d_c)] = f"Grade '{d_c.grade}' — Requires Class Retake (No Credit Earned)"

        for ex_c in excess_c_courses:
            norm_ex = normalize_code(ex_c.code)
            if norm_ex in passed_codes:
                course_audit_notes[id(ex_c)] = f"Grade '{ex_c.grade}' (Retaken and Passed)"
            else:
                course_audit_notes[id(ex_c)] = f"Excess Grade '{ex_c.grade}' — Up to 2 'C' Grades Allowed on Transcript (Requires Retake)"

        for f_c in f_completed:
            course_audit_notes[id(f_c)] = f"Grade '{f_c.grade}' — Failed (No Credit Earned)"

        # Build official transcript record (class, credit, grade in same row)
        transcript_rows: List[Dict] = []
        for c in courses:
            note = course_audit_notes.get(id(c), "")
            if not note:
                if c.status == "In Progress":
                    note = "In Progress Course"
                else:
                    note = "General Elective Course"

            transcript_rows.append({
                "Course Code": c.code,
                "Course Title": c.title if c.title else "—",
                "Credit Hours": f"{c.credits:.1f}",
                "Grade": c.grade,
                "Status": c.status,
                "Audit Requirement Role": note,
            })

        has_total_credits = (
            (credits_taken + credits_currently_taken) >= self.total_required_credits
        )
        has_min_gpa = gpa >= self.min_gpa
        has_mandatory_courses = len(missing_mandatory_courses) == 0
        has_no_d_grades = len(unretaken_d_courses) == 0
        has_allowed_c_count = len(unretaken_excess_c_courses) == 0

        eligible = (
            has_total_credits
            and has_min_gpa
            and has_mandatory_courses
            and all_sections_satisfied
            and has_no_d_grades
            and has_allowed_c_count
        )

        if eligible:
            eligibility_statement = (
                "ELIGIBLE TO GRADUATE: Student has satisfied or is currently taking "
                "all required credits, GPA, and course requirements."
            )
        else:
            reasons = []
            if not has_total_credits:
                reasons.append(
                    f"Insufficient total credits ({credits_taken + credits_currently_taken:.1f}/{self.total_required_credits:.1f})"
                )
            if not has_min_gpa:
                reasons.append(f"Cumulative GPA below required 3.00 minimum ({gpa:.2f}/{self.min_gpa:.2f})")
            if not has_no_d_grades:
                d_codes = [f"{c.code} (Grade {c.grade})" for c in unretaken_d_courses]
                reasons.append(
                    f"All 'D' grades require class retake: {', '.join(d_codes)}"
                )
            if not has_allowed_c_count:
                c_codes = [f"{c.code} (Grade {c.grade})" for c in unretaken_excess_c_courses]
                reasons.append(
                    f"Exceeded allowed 'C' grades: up to 2 'C' grades allowed on transcript, found {len(c_completed)} (retake required for: {', '.join(c_codes)})"
                )
            if not has_mandatory_courses:
                reasons.append(
                    f"Missing required courses: {', '.join(missing_mandatory_courses)}"
                )
            for sec_row in section_summary_rows:
                if "Missing" in sec_row["Fulfillment Status"] or "Needs" in sec_row["Fulfillment Status"]:
                    reasons.append(
                        f"{sec_row['Section / Category']}: {sec_row['Fulfillment Status']}"
                    )
            eligibility_statement = f"NOT ELIGIBLE TO GRADUATE: {'; '.join(reasons)}."

        return {
            "header": {
                "student_name": student_name,
                "student_id": student_id,
                "major": major_display,
                "gpa": gpa,
            },
            "table_summary": {
                "Credit Hours Taken (Completed)": credits_taken,
                "Credit Hours Currently Taken (In Progress)": credits_currently_taken,
                "Required Credit Hours": self.total_required_credits,
                "Graduation Eligibility Statement": eligibility_statement,
            },
            "section_summary_rows": section_summary_rows,
            "transcript_rows": transcript_rows,
            "core_fulfillment_rows": core_fulfillment_rows,
            "missing_courses": missing_mandatory_courses,
            "applied_substitutions": applied_subs,
            "eligible": eligible,
            "d_count": len(unretaken_d_courses),
            "c_count": len(c_completed),
            "excess_c_count": len(unretaken_excess_c_courses),
        }


# --- PARSING HELPERS ---

def _normalize_col(col: object) -> str:
    return (
        str(col)
        .strip()
        .lower()
        .replace("-", "_")
        .replace(" ", "_")
        .replace("/", "_")
    )


def _find_col(columns: List[str], aliases: Set[str]) -> Optional[str]:
    norm_map = {_normalize_col(c): c for c in columns}
    for alias in aliases:
        if alias in norm_map:
            return norm_map[alias]
    return None


def _clean_excel_cell(val: object) -> str:
    """Cleans an Excel cell, removing float artifacts like 501.0 -> '501' for codes."""
    if pd.isna(val) or val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def _read_excel_sheets(file_bytes: bytes, filename: str) -> Dict[str, pd.DataFrame]:
    """
    Reads an Excel file (.xlsx or .xls) safely across all sheets.
    Uses openpyxl with data_only=True so evaluated formula values are retrieved.
    Fallback to pd.ExcelFile for legacy .xls formats.
    """
    sheets_dict: Dict[str, pd.DataFrame] = {}

    # Method 1: openpyxl (standard for .xlsx)
    try:
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
        for sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            sheet_rows = []
            for row in ws.iter_rows(values_only=True):
                if any(v is not None and str(v).strip() != "" for v in row):
                    cleaned_row = [_clean_excel_cell(v) for v in row]
                    sheet_rows.append(cleaned_row)
            if sheet_rows:
                max_cols = max(len(r) for r in sheet_rows)
                padded_rows = [r + [""] * (max_cols - len(r)) for r in sheet_rows]
                sheets_dict[sheet_name] = pd.DataFrame(padded_rows)
        if sheets_dict:
            return sheets_dict
    except Exception:
        pass

    # Method 2: pd.ExcelFile (handles legacy .xls or alternative engines)
    try:
        buf = io.BytesIO(file_bytes)
        xl = pd.ExcelFile(buf)
        for sheet_name in xl.sheet_names:
            df = xl.parse(sheet_name=sheet_name, header=None)
            df = df.dropna(how="all").reset_index(drop=True)
            if not df.empty:
                cleaned_rows = []
                for _, r in df.iterrows():
                    cleaned_rows.append([_clean_excel_cell(v) for v in r.tolist()])
                sheets_dict[sheet_name] = pd.DataFrame(cleaned_rows)
        if sheets_dict:
            return sheets_dict
    except Exception:
        pass

    # Method 3: Direct pd.read_excel
    try:
        df = pd.read_excel(io.BytesIO(file_bytes), header=None)
        if not df.empty:
            cleaned_rows = [[_clean_excel_cell(v) for v in r.tolist()] for _, r in df.iterrows()]
            sheets_dict["Sheet1"] = pd.DataFrame(cleaned_rows)
            return sheets_dict
    except Exception as exc:
        raise ValueError(
            f"Could not read Excel file '{filename}'. Please make sure it is a valid .xlsx or .xls file. (Details: {exc})"
        )

    raise ValueError(f"Excel file '{filename}' contains no readable tables or sheets.")


def _read_csv_table(file_bytes: bytes) -> pd.DataFrame:
    """Reads a CSV file into a DataFrame without treating row 0 as header yet."""
    for enc in ("utf-8", "utf-8-sig", "latin-1", "cp1252"):
        try:
            buf = io.BytesIO(file_bytes)
            df = pd.read_csv(buf, header=None, keep_default_na=True, encoding=enc, dtype=str)
            return df.fillna("")
        except UnicodeDecodeError:
            continue
        except Exception:
            pass
    buf = io.BytesIO(file_bytes)
    return pd.read_csv(buf, header=None, keep_default_na=True).fillna("")


def _read_raw_table(file_bytes: bytes, filename: str, code_aliases: Optional[Set[str]] = None) -> pd.DataFrame:
    """Dispatches file reading to Excel reader or CSV reader, intelligently picking the right sheet."""
    name_lower = filename.lower()
    if name_lower.endswith((".xlsx", ".xls")):
        sheets = _read_excel_sheets(file_bytes, filename)
        if not sheets:
            raise ValueError(f"Excel file '{filename}' contains no readable data.")
        # If code_aliases provided, search across sheets for a matching header row
        if code_aliases:
            for s_name, s_df in sheets.items():
                for _, r in s_df.iterrows():
                    cells = [_normalize_col(v) for v in r.tolist() if str(v).strip() != ""]
                    if any(cell in code_aliases for cell in cells):
                        return s_df
        # Default to first non-empty sheet
        return list(sheets.values())[0]
    elif name_lower.endswith(".csv"):
        return _read_csv_table(file_bytes)
    else:
        raise ValueError(f"Unsupported file format for '{filename}'. Please upload an Excel (.xlsx, .xls) or CSV file.")


def clean_row_cells(row_cells: List[object]) -> List[str]:
    return [
        str(x).strip()
        for x in row_cells
        if pd.notna(x) and str(x).strip().lower() not in ["", "nan", "none", "null"]
    ]


def is_section_divider_row(row_cells: List[object]) -> Tuple[bool, Optional[str], Optional[float], bool]:
    """
    Detects section divider header rows in balance sheets, e.g.:
      'Core Courses (15 Credits)'
      'Electives (6 Credits for Non-Thesis Option)'
      'Required Courses (9 Credits)'
    Returns (is_divider, section_name, credits_needed, is_required_type).
    """
    non_empty = clean_row_cells(row_cells)
    if not non_empty:
        return False, None, None, True

    first_text = non_empty[0]
    first_lower = first_text.lower()

    section_keywords = [
        "core course", "required course", "elective", "optional course",
        "thesis", "capstone", "concentration", "track", "foundation",
        "general education", "major requirement", "prescribed elective"
    ]
    has_keyword = any(kw in first_lower for kw in section_keywords)

    # In balance sheets, these divider rows typically have text only in the first cell or two
    if has_keyword and len(non_empty) <= 3:
        match = re.search(r"(\d+(?:\.\d+)?)\s*(?:credit|cr|hr|hour)", first_text, re.I)
        credits_needed = float(match.group(1)) if match else None

        is_optional = any(
            term in first_lower
            for term in ["elective", "optional", "pool", "select", "choice", "non-thesis", "opt"]
        )
        is_required = not is_optional

        # Clean section name by removing parenthesis
        sec_name = re.sub(r"\s*\(\d+.*?\)", "", first_text).strip()
        if not sec_name:
            sec_name = first_text.strip()

        return True, sec_name, credits_needed, is_required

    return False, None, None, True


def _parse_substitutions_cell(val: object) -> List[str]:
    if pd.isna(val):
        return []
    raw = str(val).strip()
    if not raw or raw.lower() in {"none", "n/a", "na", "-"}:
        return []
    for sep in [";", "|", "/"]:
        raw = raw.replace(sep, ",")
    return [item.strip() for item in raw.split(",") if item.strip()]


def parse_curriculum_sheet(file_bytes: bytes, filename: str) -> Dict:
    code_aliases = {
        "code", "course_code", "course", "required_course", "class_code", "class"
    }
    title_aliases = {"title", "course_title", "course_name", "name", "description"}
    credit_aliases = {"credits", "credit_hours", "credit", "hours", "units"}
    req_aliases = {
        "required", "is_required", "requirement", "requirement_type", "type", "category", "core", "status"
    }
    sub_aliases = {
        "substitutions", "substitution", "allowed_substitutions",
        "substitute", "substitutes", "equivalents", "equivalent_courses",
        "substitution_options",
    }
    sec_credits_aliases = {
        "section_credits", "category_credits", "credits_needed", "section_credit_hours", "category_credit_hours"
    }

    raw_df = _read_raw_table(file_bytes, filename, code_aliases=code_aliases)

    metadata: Dict[str, str] = {}
    header_row_idx: Optional[int] = None

    # Search for header row
    for idx, row in raw_df.iterrows():
        cells = [
            _normalize_col(v)
            for v in row.tolist()
            if pd.notna(v) and str(v).strip() != ""
        ]
        if any(cell in code_aliases for cell in cells):
            header_row_idx = int(idx)
            break

        non_empty = [
            str(v).strip()
            for v in row.tolist()
            if pd.notna(v) and str(v).strip() != ""
        ]
        if len(non_empty) >= 2:
            key = _normalize_col(non_empty[0].rstrip(":"))
            metadata[key] = non_empty[1]
        elif len(non_empty) == 1 and ":" in non_empty[0]:
            k, v = non_empty[0].split(":", 1)
            metadata[_normalize_col(k)] = v.strip()

    if header_row_idx is None:
        raise ValueError(
            "Could not locate a course code column (e.g., 'Course' or 'Code') in the curriculum sheet."
        )

    headers = [
        str(v).strip() if pd.notna(v) and str(v).strip() != "" else f"col_{i}"
        for i, v in enumerate(raw_df.iloc[header_row_idx].tolist())
    ]
    raw_data_df = raw_df.iloc[header_row_idx + 1 :].copy()
    raw_data_df.columns = headers
    raw_data_df = raw_data_df.dropna(how="all").reset_index(drop=True)

    cols = list(raw_data_df.columns)
    code_col = _find_col(cols, code_aliases)
    title_col = _find_col(cols, title_aliases)
    credit_col = _find_col(cols, credit_aliases)
    req_col = _find_col(cols, req_aliases)
    sub_col = _find_col(cols, sub_aliases)
    sec_credits_col = _find_col(cols, sec_credits_aliases)
    major_col = _find_col(cols, {"major", "program", "degree_program"})
    total_req_col = _find_col(
        cols, {"required_credit_hours", "total_required_credits", "required_credits"}
    )
    min_gpa_col = _find_col(cols, {"min_gpa", "minimum_gpa", "required_gpa"})

    sections_dict: Dict[str, RequirementSection] = {}
    current_section_name = "Core Courses"
    current_section_is_req = True
    current_section_credits = 0.0

    curriculum_courses: List[CurriculumCourse] = []
    substitutions: Dict[str, List[str]] = {}

    for _, row in raw_data_df.iterrows():
        row_cells = row.tolist()

        # 1. Check if this row is a section divider header (e.g. 'Electives (6 Credits)')
        is_div, div_name, div_credits, div_is_req = is_section_divider_row(row_cells)
        if is_div:
            current_section_name = div_name
            current_section_is_req = div_is_req
            current_section_credits = div_credits if div_credits is not None else 0.0
            continue

        raw_code = row.get(code_col) if code_col else None
        if pd.isna(raw_code) or str(raw_code).strip() == "":
            continue

        code_str = str(raw_code).strip()
        # Skip summary lines like 'Total Credit Hours'
        if any(term in code_str.lower() for term in ["total", "gpa", "signature", "dean", "student name"]):
            continue

        title = (
            str(row.get(title_col, "")).strip()
            if title_col and pd.notna(row.get(title_col))
            else ""
        )

        credits_val = 3.0
        if credit_col and pd.notna(row.get(credit_col)):
            try:
                credits_val = float(row.get(credit_col))
            except ValueError:
                credits_val = 3.0

        # Determine section and requirement type (Required vs Optional)
        item_category = current_section_name
        item_is_required = current_section_is_req
        item_sec_credits = current_section_credits

        if req_col and pd.notna(row.get(req_col)):
            req_text = str(row.get(req_col)).strip().lower()
            if any(term in req_text for term in ["optional", "elective", "opt", "no", "false", "0"]):
                item_is_required = False
                if item_category == "Core Courses":
                    item_category = "Electives"
            elif any(term in req_text for term in ["yes", "required", "core", "mandatory", "req", "1"]):
                item_is_required = True

        if sec_credits_col and pd.notna(row.get(sec_credits_col)):
            try:
                item_sec_credits = float(row.get(sec_credits_col))
            except ValueError:
                pass

        subs = _parse_substitutions_cell(row.get(sub_col)) if sub_col else []
        if subs:
            substitutions[code_str] = subs

        course_obj = CurriculumCourse(
            code=code_str,
            title=title,
            credits=credits_val,
            category=item_category,
            is_required=item_is_required,
            substitutions=subs,
        )
        curriculum_courses.append(course_obj)

        if item_category not in sections_dict:
            sections_dict[item_category] = RequirementSection(
                name=item_category,
                is_required_type=item_is_required,
                credits_needed=item_sec_credits,
                courses=[],
            )
        sections_dict[item_category].courses.append(course_obj)
        if item_sec_credits > 0 and sections_dict[item_category].credits_needed == 0:
            sections_dict[item_category].credits_needed = item_sec_credits

    if not curriculum_courses:
        raise ValueError("No valid courses were extracted from the curriculum sheet.")

    # Calculate default credits needed for sections that didn't have explicit credits stated
    for sec_name, sec_obj in sections_dict.items():
        if sec_obj.credits_needed == 0:
            if sec_obj.is_required_type:
                sec_obj.credits_needed = sum(c.credits for c in sec_obj.courses)
            else:
                sec_obj.credits_needed = min(6.0, sum(c.credits for c in sec_obj.courses))

    sections_list = list(sections_dict.values())

    major = metadata.get("major") or metadata.get("program")
    if not major and major_col and raw_data_df[major_col].dropna().shape[0] > 0:
        major = str(raw_data_df[major_col].dropna().iloc[0]).strip()

    req_credits: Optional[float] = None
    for k in ("required_credit_hours", "total_required_credits", "required_credits"):
        if k in metadata:
            try:
                req_credits = float(metadata[k])
                break
            except ValueError:
                pass
    if req_credits is None and total_req_col and raw_data_df[total_req_col].dropna().shape[0] > 0:
        try:
            req_credits = float(raw_data_df[total_req_col].dropna().iloc[0])
        except ValueError:
            pass
    if req_credits is None:
        req_credits = sum(s.credits_needed for s in sections_list)

    min_gpa: Optional[float] = None
    for k in ("min_gpa", "minimum_gpa", "required_gpa"):
        if k in metadata:
            try:
                min_gpa = float(metadata[k])
                break
            except ValueError:
                pass
    if min_gpa is None and min_gpa_col and raw_data_df[min_gpa_col].dropna().shape[0] > 0:
        try:
            min_gpa = float(raw_data_df[min_gpa_col].dropna().iloc[0])
        except ValueError:
            pass

    # Preview dataframe for UI
    preview_df = pd.DataFrame([
        {
            "Course Code": c.code,
            "Course Title": c.title,
            "Credits": c.credits,
            "Section / Category": c.category,
            "Requirement Type": "Required" if c.is_required else "Optional / Elective",
            "Substitution Options": ", ".join(c.substitutions) if c.substitutions else "None",
        }
        for c in curriculum_courses
    ])

    return {
        "courses": curriculum_courses,
        "sections": sections_list,
        "substitutions": substitutions,
        "major": major,
        "required_credits": req_credits,
        "min_gpa": min_gpa,
        "preview_df": preview_df,
    }


def parse_transcript_file(
    file_bytes: bytes, filename: str, default_major: str
) -> List[Dict]:
    code_aliases = {"code", "course_code", "course", "class_code", "class"}
    title_aliases = {"title", "course_title", "course_name", "name", "description"}
    credit_aliases = {"credits", "credit_hours", "credit", "hours", "units"}
    grade_aliases = {"grade", "final_grade", "letter_grade"}
    status_aliases = {"status", "course_status", "enrollment_status"}
    student_name_aliases = {"student_name", "student", "full_name"}
    student_id_aliases = {"student_id", "id", "sid"}
    major_aliases = {"major", "program", "degree_program"}

    raw_df = _read_raw_table(file_bytes, filename, code_aliases=code_aliases)

    metadata: Dict[str, str] = {}
    header_row_idx: Optional[int] = None

    for idx, row in raw_df.iterrows():
        cells = [
            _normalize_col(v)
            for v in row.tolist()
            if pd.notna(v) and str(v).strip() != ""
        ]
        if any(cell in code_aliases for cell in cells):
            header_row_idx = int(idx)
            break

        non_empty = [
            str(v).strip()
            for v in row.tolist()
            if pd.notna(v) and str(v).strip() != ""
        ]
        if len(non_empty) >= 2:
            key = _normalize_col(non_empty[0].rstrip(":"))
            metadata[key] = non_empty[1]
        elif len(non_empty) == 1 and ":" in non_empty[0]:
            k, v = non_empty[0].split(":", 1)
            metadata[_normalize_col(k)] = v.strip()

    if header_row_idx is None:
        raise ValueError(
            "Could not locate course code ('code'), credits ('credits'), and grade ('grade') headers in transcript."
        )

    headers = [
        str(v).strip() if pd.notna(v) and str(v).strip() != "" else f"col_{i}"
        for i, v in enumerate(raw_df.iloc[header_row_idx].tolist())
    ]
    df = raw_df.iloc[header_row_idx + 1 :].copy()
    df.columns = headers
    df = df.dropna(how="all").reset_index(drop=True)

    cols = list(df.columns)
    code_col = _find_col(cols, code_aliases)
    credit_col = _find_col(cols, credit_aliases)
    grade_col = _find_col(cols, grade_aliases)

    if not code_col or not credit_col or not grade_col:
        raise ValueError(
            "Transcript must contain course code ('code'), credit hours ('credits'), and grade ('grade') columns."
        )

    title_col = _find_col(cols, title_aliases)
    status_col = _find_col(cols, status_aliases)
    s_name_col = _find_col(cols, student_name_aliases)
    s_id_col = _find_col(cols, student_id_aliases)
    s_major_col = _find_col(cols, major_aliases)

    meta_name = metadata.get("student_name") or metadata.get("name")
    meta_id = metadata.get("student_id") or metadata.get("id")
    meta_major = metadata.get("major") or metadata.get("program") or default_major

    has_row_student_info = bool(s_name_col and s_id_col)
    has_meta_student_info = bool(meta_name and meta_id)

    if not has_row_student_info and not has_meta_student_info:
        raise ValueError(
            "Transcript must include Student Name and Student ID (either as columns or header rows)."
        )

    grouped: Dict[Tuple[str, str, str], List[CourseEntry]] = {}

    for _, row in df.iterrows():
        raw_code = row.get(code_col)
        raw_credits = row.get(credit_col)
        if pd.isna(raw_code) or str(raw_code).strip() == "" or pd.isna(raw_credits):
            continue

        s_name = (
            str(row.get(s_name_col)).strip()
            if s_name_col and pd.notna(row.get(s_name_col))
            else (meta_name or "")
        )
        s_id = (
            str(row.get(s_id_col)).strip()
            if s_id_col and pd.notna(row.get(s_id_col))
            else (meta_id or "")
        )
        s_major = (
            str(row.get(s_major_col)).strip()
            if s_major_col and pd.notna(row.get(s_major_col))
            else meta_major
        )

        if not s_name or not s_id:
            continue

        grade_val = (
            str(row.get(grade_col)).strip()
            if pd.notna(row.get(grade_col))
            else "IP"
        )
        if not grade_val:
            grade_val = "IP"

        if status_col and pd.notna(row.get(status_col)) and str(row.get(status_col)).strip():
            raw_status = str(row.get(status_col)).strip().lower()
            status_val = (
                "In Progress"
                if raw_status in {"in progress", "in_progress", "ip", "current", "enrolled"}
                else "Completed"
            )
        else:
            status_val = (
                "In Progress"
                if grade_val.upper() in DegreeAuditor.IN_PROGRESS_GRADES
                else "Completed"
            )

        entry = CourseEntry(
            code=str(raw_code).strip(),
            title=(
                str(row.get(title_col)).strip()
                if title_col and pd.notna(row.get(title_col))
                else ""
            ),
            credits=float(raw_credits),
            grade=grade_val,
            status=status_val,
        )
        grouped.setdefault((s_id, s_name, s_major), []).append(entry)

    if not grouped:
        raise ValueError("No valid student course records found in the transcript.")

    return [
        {
            "student_id": s_id,
            "student_name": s_name,
            "major": s_major,
            "courses": courses,
        }
        for (s_id, s_name, s_major), courses in grouped.items()
    ]


# --- SAMPLE CSV TEMPLATES FOR DOWNLOAD ---

SAMPLE_CURRICULUM_CSV = (
    "course_code,course_title,credits,category,required,substitutions,section_credits_needed\\n"
    "ISCS 0504,Data Networks & Cloud Computing,3,Core Courses,Yes,,15\\n"
    "ISCS 0506,Database Systems,3,Core Courses,Yes,,15\\n"
    "ISCS 0510,Statistics with R,3,Core Courses,Yes,,15\\n"
    "ISCS 0530,Information Security,3,Core Courses,Yes,,15\\n"
    "ISCS 0531,Network Security and Management,3,Core Courses,Yes,,15\\n"
    "ISCS 0505,Introduction to Cybersecurity,3,Required Courses,Yes,,9\\n"
    "ISCS 0532,Info. Sec. Policy and Risk,3,Required Courses,Yes,,9\\n"
    "ISCS 0536,Mobile Security,3,Required Courses,Yes,,9\\n"
    "ISCS 0534,Software Security,3,Electives,No,,6\\n"
    "ISCS 0537,Computer Forensics,3,Electives,No,,6\\n"
    "ISCS 0538,Web Application Security,3,Electives,No,,6\\n"
    "ISCS 0539,Data Analytics,3,Electives,No,,6\\n"
    "ISCS 0540,Big Data Analytics,3,Electives,No,,6\\n"
    "ISCS 0550,Data Mining & Machine Learning,3,Electives,No,,6\\n"
    "ISCS 0560,Internet of Things,3,Electives,No,,6\\n"
    "ISCS 0580,Special Topics,3,Electives,No,,6\\n"
)

SAMPLE_TRANSCRIPT_CSV = (
    "student_name,student_id,major,code,title,credits,grade,status\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0504,Data Networks & Cloud Computing,3,A,Completed\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0506,Database Systems,3,A,Completed\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0510,Statistics with R,3,B,Completed\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0530,Information Security,3,B,Completed\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0531,Network Security and Management,3,A,Completed\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0505,Introduction to Cybersecurity,3,A,Completed\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0532,Info. Sec. Policy and Risk,3,A,Completed\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0536,Mobile Security,3,A,Completed\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0534,Software Security,3,A,Completed\\n"
    "Elena Rodriguez,TU-1004,MS in Information Systems & Computer Security,ISCS 0537,Computer Forensics,3,A,Completed\\n"
)


# --- STREAMLIT UI ---

st.title("🎓 Student Degree Audit Portal")
st.markdown(
    "Upload your **Curriculum Sheet** (categorized by Required vs. Optional/Elective classes with section credits needed) "
    "and **Student Transcript(s)** — audits execute automatically with transcript-style records."
)

with st.expander("📥 Need formatting templates? Download sample CSV files"):
    t_col1, t_col2 = st.columns(2)
    with t_col1:
        st.download_button(
            "Download Sample Curriculum Sheet (.csv)",
            data=SAMPLE_CURRICULUM_CSV,
            file_name="sample_curriculum_sheet.csv",
            mime="text/csv",
        )
    with t_col2:
        st.download_button(
            "Download Sample Transcript (.csv)",
            data=SAMPLE_TRANSCRIPT_CSV,
            file_name="sample_transcript.csv",
            mime="text/csv",
        )

# Step 1: Upload Curriculum Sheet
st.subheader("1️⃣ Upload Curriculum Sheet (Required — Excel & CSV)")
curriculum_file = st.file_uploader(
    "Upload Curriculum Sheet (.xlsx, .xls, .csv) detailing required courses, optional/elective pools, and substitutions",
    type=["xlsx", "xls", "csv"],
    key="curriculum_uploader",
)

if "program_major_input" not in st.session_state:
    st.session_state["program_major_input"] = "MS in Information Systems & Computer Security"
if "required_credits_input" not in st.session_state:
    st.session_state["required_credits_input"] = 30.0
if "min_gpa_input" not in st.session_state:
    st.session_state["min_gpa_input"] = 3.0
if "curriculum_signature" not in st.session_state:
    st.session_state["curriculum_signature"] = None
if "custom_section_credits" not in st.session_state:
    st.session_state["custom_section_credits"] = {}

parsed_curriculum = None
if curriculum_file is not None:
    try:
        curriculum_bytes = curriculum_file.getvalue()
        parsed_curriculum = parse_curriculum_sheet(
            curriculum_bytes, curriculum_file.name
        )
        curr_sig = hashlib.md5(curriculum_bytes).hexdigest()
        if st.session_state["curriculum_signature"] != curr_sig:
            st.session_state["curriculum_signature"] = curr_sig
            if parsed_curriculum.get("major"):
                st.session_state["program_major_input"] = parsed_curriculum["major"]
            if parsed_curriculum.get("required_credits") is not None:
                st.session_state["required_credits_input"] = float(
                    parsed_curriculum["required_credits"]
                )
            if parsed_curriculum.get("min_gpa") is not None:
                st.session_state["min_gpa_input"] = float(parsed_curriculum["min_gpa"])
            st.session_state["custom_section_credits"] = {
                sec.name: sec.credits_needed for sec in parsed_curriculum["sections"]
            }

        st.success(
            f"Loaded curriculum from `{curriculum_file.name}` with "
            f"**{len(parsed_curriculum['sections'])} requirement section(s)**."
        )

        with st.expander("📋 View Parsed Curriculum Sections & Course List", expanded=False):
            # Section summary preview
            sec_preview = pd.DataFrame([
                {
                    "Section / Category": sec.name,
                    "Requirement Type": "Required (All Mandatory)" if sec.is_required_type else "Optional / Elective Pool",
                    "Credits Needed": sec.credits_needed,
                    "Course Count in Pool": len(sec.courses),
                }
                for sec in parsed_curriculum["sections"]
            ])
            st.markdown("**Requirement Sections Detected:**")
            st.dataframe(sec_preview, use_container_width=True, hide_index=True)

            st.markdown("**Full Course Breakdown:**")
            st.dataframe(
                parsed_curriculum["preview_df"],
                use_container_width=True,
                hide_index=True,
            )
    except Exception as exc:
        st.error(f"Could not read curriculum sheet: {exc}")

# Sidebar Program Thresholds & Section Credits Needed
st.sidebar.header("⚙️ Program Thresholds")
program_major = st.sidebar.text_input(
    "Program Major", key="program_major_input"
)
required_credits = st.sidebar.number_input(
    "Total Required Credit Hours", min_value=1.0, step=1.0, key="required_credits_input"
)
min_gpa = st.sidebar.number_input(
    "Minimum Cumulative GPA",
    min_value=3.0,
    max_value=4.0,
    step=0.1,
    key="min_gpa_input",
    help="Graduate students must maintain at least a 3.0 cumulative GPA to be eligible for graduation.",
)

thesis_equiv_option = st.sidebar.checkbox(
    "Thesis is Equivalent to Electives (Either/Or Track)",
    value=True,
    help="When enabled, completing either the required Electives OR the Thesis fulfills the graduation requirement.",
)

# Sidebar fine-tuning for section credit requirements
if parsed_curriculum and parsed_curriculum.get("sections"):
    st.sidebar.markdown("---")
    st.sidebar.header("🎯 Section Credits Needed")
    for sec in parsed_curriculum["sections"]:
        cur_val = float(st.session_state["custom_section_credits"].get(sec.name, sec.credits_needed))
        new_val = st.sidebar.number_input(
            f"{sec.name} ({'Required' if sec.is_required_type else 'Optional Pool'})",
            min_value=0.0,
            value=cur_val,
            step=1.0,
            key=f"sec_cred_{sec.name}",
        )
        sec.credits_needed = new_val

# Step 2: Upload Student Transcript(s)
st.subheader("2️⃣ Upload Student Transcript(s) (Required — Excel & CSV)")
transcript_files = st.file_uploader(
    "Upload one or more Student Transcript files (.xlsx, .xls, .csv) — audits execute automatically upon upload",
    type=["xlsx", "xls", "csv"],
    accept_multiple_files=True,
    key="transcript_uploader",
)

parsed_students: List[Dict] = []
transcript_errors: List[str] = []

if transcript_files:
    for t_file in transcript_files:
        try:
            students_in_file = parse_transcript_file(
                t_file.getvalue(), t_file.name, program_major
            )
            parsed_students.extend(students_in_file)
        except Exception as exc:
            transcript_errors.append(f"`{t_file.name}`: {exc}")

    for err in transcript_errors:
        st.error(f"Could not read transcript {err}")

    if parsed_students:
        st.success(
            f"Loaded transcript data for **{len(parsed_students)} student(s)** "
            f"across **{len(transcript_files) - len(transcript_errors)} file(s)**."
        )

# Automatic Audit Execution
if parsed_curriculum is None or not parsed_students:
    missing_items = []
    if parsed_curriculum is None:
        missing_items.append("a **Curriculum Sheet**")
    if not parsed_students:
        missing_items.append("one or more **Student Transcripts**")
    st.info(
        f"Upload {' and '.join(missing_items)} above — the audit report will generate automatically."
    )
else:
    auditor = DegreeAuditor(
        major=program_major,
        total_required_credits=required_credits,
        min_gpa=min_gpa,
        sections=parsed_curriculum["sections"],
        substitutions=parsed_curriculum["substitutions"],
        thesis_elective_equivalent=thesis_equiv_option,
    )

    st.markdown("---")
    st.markdown("## 🎓 Official Degree Audit & Academic Record")

    export_rows: List[Dict] = []

    for idx, student in enumerate(parsed_students):
        if idx > 0:
            st.markdown("---")

        res = auditor.audit_student(
            student_name=student["student_name"],
            student_id=student["student_id"],
            courses=student["courses"],
            student_major=student["major"],
        )
        h = res["header"]
        t = res["table_summary"]

        # 1. Top Student Profile Header Block
        st.markdown(f"### Student: **{h['student_name']}** ({h['student_id']})")
        header_table_df = pd.DataFrame([{
            "Student Name": h["student_name"],
            "Student ID": h["student_id"],
            "Major / Program": h["major"],
            "Cumulative GPA": f"{h['gpa']:.2f}",
        }])
        st.table(header_table_df)

        # 2. Graduation Status Banner
        if res["eligible"]:
            st.success(f"🎉 **{t['Graduation Eligibility Statement']}**")
        else:
            st.error(f"⚠️ **{t['Graduation Eligibility Statement']}**")

        # 3. Vertical Title / Horizontal Output Summary Table
        audit_table_data = {
            "Metric / Title": [
                "Student Name",
                "Student ID",
                "Major",
                "Cumulative GPA",
                "Credit Hours Taken (Completed)",
                "Credit Hours Currently Taken (In Progress)",
                "Required Credit Hours",
                "Graduation Eligibility Statement",
            ],
            "Student Details & Audit Output": [
                h["student_name"],
                h["student_id"],
                h["major"],
                f"{h['gpa']:.2f}",
                f"{t['Credit Hours Taken (Completed)']:.1f}",
                f"{t['Credit Hours Currently Taken (In Progress)']:.1f}",
                f"{t['Required Credit Hours']:.1f}",
                t["Graduation Eligibility Statement"],
            ],
        }
        st.markdown("**Summary Table:**")
        st.table(pd.DataFrame(audit_table_data))

        # 4. Section & Category Requirements Table
        st.markdown("**Section & Category Credit Requirements:**")
        st.table(pd.DataFrame(res["section_summary_rows"]))

        # 5. Official Course Transcript Record (Matching Class, Credits, Grade in same row)
        st.markdown("**Official Course Transcript Record:**")
        st.table(pd.DataFrame(res["transcript_rows"]))

        # 6. Mandatory Core Fulfillment & Substitutions
        if res["core_fulfillment_rows"]:
            with st.expander(f"Required Course & Substitution Mapping ({h['student_name']})", expanded=False):
                st.table(pd.DataFrame(res["core_fulfillment_rows"]))

        export_rows.append({
            "Student Name": h["student_name"],
            "Student ID": h["student_id"],
            "Major": h["major"],
            "Cumulative GPA": round(h["gpa"], 2),
            "Credit Hours Taken (Completed)": t["Credit Hours Taken (Completed)"],
            "Credit Hours Currently Taken (In Progress)": t["Credit Hours Currently Taken (In Progress)"],
            "Required Credit Hours": t["Required Credit Hours"],
            "Graduation Eligibility Statement": t["Graduation Eligibility Statement"],
        })

    if export_rows:
        export_df = pd.DataFrame(export_rows)
        st.download_button(
            "⬇️ Download Audit Summary (.csv)",
            data=export_df.to_csv(index=False),
            file_name="degree_audit_results.csv",
            mime="text/csv",
        )

