"""
Data normalization and entity standardization utilities.
Cleans student IDs, branch names, package values, and drive names.
"""

import re

def normalize_roll_number(raw_roll):
    """
    Standardize Amrita roll numbers into format: BL.EN.U4<BRANCH><YEAR><NUM>
    Handles lowercase, spacing, extra/missing periods, and shorthand forms.
    Examples:
      ' bl.en.u4cse23263 ' -> 'BL.EN.U4CSE23263'
      'BL.EN.U4.AIE23101 ' -> 'BL.EN.U4AIE23101'
      'CSE23253' -> 'BL.EN.U4CSE23253'
    """
    if not raw_roll:
        return ""
    
    roll = str(raw_roll).strip().upper()
    # Remove extra spaces inside
    roll = re.sub(r'\s+', '', roll)
    
    # Handle shorthand like CSE23253 or AIE23001
    short_match = re.match(r'^(CSE|AIE|AID|ECE|EEE|MECH)(\d{5})$', roll)
    if short_match:
        return f"BL.EN.U4{short_match.group(1)}{short_match.group(2)}"
    
    # Remove extraneous dots like U4.AIE -> U4AIE
    roll = re.sub(r'U4\.', 'U4', roll)
    
    # Ensure correct format BL.EN.U4...
    return roll

def normalize_branch(raw_branch, roll_number=""):
    """
    Standardize branch strings to one of the 3 canonical names:
      - Computer Science and Engineering
      - Computer Science and Engineering - Artificial Intelligence
      - Artificial Intelligence and Data Science
    """
    s = (str(raw_branch) if raw_branch else "").lower()
    r = (str(roll_number) if roll_number else "").upper()
    
    if "robotics" in s or "rae" in s or "U4RAE" in r:
        return "Robotics and Artificial Intelligence"
    elif "mechanical" in s or "mee" in s or "U4MEE" in r:
        return "Mechanical Engineering"
    elif "data science" in s or "aid" in s or "U4AID" in r:
        return "Artificial Intelligence and Data Science"
    elif "artificial intelligence" in s or "aie" in s or "cse-ai" in s or "cse - ai" in s or "U4AIE" in r:
        return "Computer Science and Engineering - Artificial Intelligence"
    elif "computer science" in s or "cse" in s or "U4CSE" in r:
        return "Computer Science and Engineering"
    return raw_branch or "Unknown"

def parse_cgpa(val):
    """Safely parse CGPA to float with 2 decimal precision."""
    if val is None or val == "":
        return None
    try:
        # Match first float in string
        match = re.search(r'(\d+(\.\d+)?)', str(val))
        if match:
            return round(float(match.group(1)), 2)
    except (ValueError, TypeError):
        pass
    return None

def parse_ctc(raw_ctc):
    """
    Normalize salary string to numerical LPA (Lakhs Per Annum).
    Examples:
      '709000' -> 7.09
      '₹ 10.80 LPA' -> 10.8
      '16L LPA' -> 16.0
      '15L – 17L' -> 16.0 (midpoint)
    """
    if not raw_ctc or str(raw_ctc).strip() in ["—", "-", "", "0"]:
        return 0.0
    
    s = str(raw_ctc).replace('₹', '').replace(',', '').strip()
    
    # Check for range: e.g. 15L - 17L
    range_match = re.search(r'(\d+(?:\.\d+)?)\s*(?:L|LPA)?\s*[–-]\s*(\d+(?:\.\d+)?)\s*(?:L|LPA)?', s, re.IGNORECASE)
    if range_match:
        low = float(range_match.group(1))
        high = float(range_match.group(2))
        return round((low + high) / 2.0, 2)
    
    # Check for Lakh notation: 16L or 10.8 LPA
    lpa_match = re.search(r'(\d+(?:\.\d+)?)\s*(?:L|LPA)', s, re.IGNORECASE)
    if lpa_match:
        return round(float(lpa_match.group(1)), 2)
    
    # Check for raw rupee integer: 709000
    try:
        val = float(s)
        if val > 1000:
            return round(val / 100000.0, 2)
        return round(val, 2)
    except ValueError:
        pass
        
    return 0.0
