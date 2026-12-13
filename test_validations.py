import re
from airline_system import validate_airport_name_and_city, validate_airport_id, validate_city_for_dispatch


def validate_full_name(name):
    """
    Validates profile names under the following rules:
    - Contains only alphabetic letters (A-Z, a-z) and single spaces.
    - Length must be between 3 and 30 characters (inclusive).
    - User must enter at least one word.
    - Each word must contain at least 2 letters.
    - No numbers or special characters are allowed.
    - No leading, trailing, or multiple consecutive spaces.
    - Reject common invalid inputs such as 'asdf', 'qwerty', 'test', 'zxcv' (case-insensitive substrings).
    - Reject consecutive repeated characters (3 or more, e.g., 'Aaaaaaa' or 'aaa', case-insensitive).
    - Reject gibberish / keyboard mash (e.g. 5+ consecutive consonants/vowels, unless containing typical blends like 'str'/'sch').
    """
    if not name:
        return False
    
    # 1. Name length check: between 3 and 30 characters
    if not (3 <= len(name) <= 30):
        return False

    # 2. Structural pattern: only letters separated by single space
    # enforce each word containing at least 2 letters
    # starts and ends with a word (no leading/trailing whitespace), single spaces only
    if not re.match(r"^[a-zA-Z]{2,}(?: [a-zA-Z]{2,})*$", name):
        return False

    # 3. Reject common invalid inputs: 'asdf', 'qwerty', 'test', 'zxcv' (case-insensitive substrings)
    invalid_substrings = {"asdf", "qwerty", "test", "zxcv"}
    name_lower = name.lower()
    if any(sub in name_lower for sub in invalid_substrings):
        return False

    # 4. Reject repeated character patterns of 3 or more (e.g. 'Aaaaaaa', 'aaa', case-insensitive)
    if re.search(r"(?i)([a-z])\1\1", name):
        return False

    # 5. Reject gibberish consonant and vowel mash patterns in any word
    words = name_lower.split()
    for w in words:
        # Reject 5 or more consecutive vowels (e.g. 'aeiouy' blends like 'aeiou')
        if re.search(r"[aeiouy]{5,}", w):
            return False
            
        # Find 5 or more consecutive consonants
        consonants_seqs = re.findall(r"[b-df-hj-np-tv-z]{5,}", w)
        for seq in consonants_seqs:
            # Allow common multi-consonant blends in names (e.g., 'str' in Armstrong, 'sch' in Schmidt)
            if not ("str" in seq or "sch" in seq):
                return False

    return True

def validate_email(email):
    # Cannot start with number, numbers only after 4 letters
    # Extensions: .com, .in, .ac
    # Max length 30
    if len(email) > 30: return False
    # Check if first 4 chars are letters
    if not re.match(r"^[a-zA-Z]{4}", email): return False
    # Check overall structure and allowed TLDs
    return bool(re.match(r"^[a-zA-Z]{4}[a-zA-Z0-9.\-_]*@[\w\-]+\.(com|in|ac)$", email))

def validate_phone(phone):
    # exactly 10 digits, no letters
    return bool(re.match(r"^\d{10}$", phone))

def validate_password(password):
    # 8-12 characters, letters, special characters, numbers combo
    if len(password) < 8 or len(password) > 12: return False
    has_letter = bool(re.search(r"[a-zA-Z]", password))
    has_num = bool(re.search(r"\d", password))
    has_special = bool(re.search(r"[@$!%*?&#]", password))
    return has_letter and has_num and has_special

def validate_pnr(pnr):
    # 9 chars, alphanumeric, no all-zeros
    if len(pnr) != 9: return False
    if pnr == "000000000": return False
    return bool(re.match(r"^[a-zA-Z0-9]{9}$", pnr))

# Test Cases
print("\n--- Full Name Validation Tests ---")
test_names = [
    ("John Doe", True, "Standard valid first and last name"),
    ("Jane Mary Smith", True, "Three-word valid name"),
    ("Very Long Name Indeed Wow", True, "Long valid name (25 chars)"),
    ("Adele", True, "Valid single-word name"),
    ("John", True, "Valid single-word name"),
    ("Armstrong", True, "Valid name with 5 consecutive consonants (has str)"),
    ("Lachschmidt", True, "Valid name with 6 consecutive consonants (has sch)"),
    ("Jo", False, "Too short (< 3 chars)"),
    ("Very Long Name Indeed Wow Yes Indeed", False, "Too long (> 30 chars)"),
    ("J Doe", False, "Word length too short (< 2 letters)"),
    ("Jo D", False, "Word length too short (< 2 letters)"),
    ("John  Doe", False, "Consecutive space check"),
    (" John Doe", False, "Leading space check"),
    ("John Doe ", False, "Trailing space check"),
    ("John D0e", False, "Numbers not allowed"),
    ("John Doe!", False, "Special characters not allowed"),
    ("asdf qwerty", False, "Common placeholders rejected"),
    ("test user", False, "Common placeholders rejected"),
    ("Aaaaaaa Doe", False, "Repeated characters rejected"),
    ("John Bbbbb", False, "Repeated characters rejected"),
    ("uqwwidshjl", False, "Keyboard mash rejected (5+ consecutive consonants)"),
    ("asdfghjkl", False, "Home row keyboard walk rejected"),
    ("zxcvbnm", False, "Bottom row keyboard mash rejected"),
    ("aeiouaeiou", False, "Gibberish repeating vowels rejected"),
]

for name, expected, desc in test_names:
    result = validate_full_name(name)
    status = "Pass" if result == expected else "FAIL"
    print(f"[{status}] '{name}' ({desc}): Expected={expected}, Got={result}")

print(f"Email 'abcd12@mail.com': {validate_email('abcd12@mail.com')}")
print(f"Email 'abc12@mail.com': {validate_email('abc12@mail.com')}")
print(f"Email 'abcd@mail.xyz': {validate_email('abcd@mail.xyz')}")
print(f"Email 'abcd' + 'a'*25 + '@m.com': {validate_email('abcd' + 'a'*25 + '@m.com')}")

print(f"Phone '1234567890': {validate_phone('1234567890')}")
print(f"Phone '123456789a': {validate_phone('123456789a')}")

print(f"Pass 'Strong1!': {validate_password('Strong1!')}")
print(f"Pass 'weak': {validate_password('weak')}")
print(f"Pass 'NoSpecial1': {validate_password('NoSpecial1')}")

print(f"PNR 'ABC123456': {validate_pnr('ABC123456')}")
print(f"PNR '000000000': {validate_pnr('000000000')}")

# Airport validation tests
print(f"Airport 'Jaiprakash Narayan International Airport', city 'Patna': {validate_airport_name_and_city('Jaiprakash Narayan International Airport', 'Patna')[0]}")
print(f"Airport 'jaiprakash narayan international airport', city 'patna' (Case Insensitive): {validate_airport_name_and_city('jaiprakash narayan international airport', 'patna')[0]}")
print(f"Airport 'Dabolim Airport', city 'Whole state': {validate_airport_name_and_city('Dabolim Airport', 'Whole state')[0]}")
print(f"Airport 'Dabolim', city 'Whole state' (Without suffix): {validate_airport_name_and_city('Dabolim', 'Whole state')[0]}")
print(f"Airport 'Dabolim Airport', city 'Goa' (Wrong city): {validate_airport_name_and_city('Dabolim Airport', 'Goa')[0]}")
print(f"Airport 'Nonexistent Airport', city 'Patna': {validate_airport_name_and_city('Nonexistent Airport', 'Patna')[0]}")

# Airport ID state derivation tests
print(f"Airport ID 'BIH001', state 'Bihar': {validate_airport_id('BIH001', 'Bihar')}")
print(f"Airport ID 'bih001', state 'Bihar' (Case Insensitive): {validate_airport_id('bih001', 'Bihar')}")
print(f"Airport ID 'AND123', state 'Andaman and Nicobar Islands': {validate_airport_id('AND123', 'Andaman and Nicobar Islands')}")
print(f"Airport ID 'TAM999', state 'Tamil Nadu': {validate_airport_id('TAM999', 'Tamil Nadu')}")
print(f"Airport ID 'BIH000', state 'Bihar' (Zero-only code nodes): {validate_airport_id('BIH000', 'Bihar')}")
print(f"Airport ID 'DEL01', state 'Delhi' (Not 3 digits): {validate_airport_id('DEL01', 'Delhi')}")
print(f"Airport ID 'BOM1234', state 'Maharashtra' (Not 6 chars total): {validate_airport_id('BOM1234', 'Maharashtra')}")
print(f"Airport ID 'XXX001', state 'Bihar' (Wrong state prefix): {validate_airport_id('XXX001', 'Bihar')}")

# Flight dispatch city validation tests
print("\n--- Flight Dispatch City validation tests ---")
print(f"City 'Patna' (Valid official city): {validate_city_for_dispatch('Patna')}")
print(f"City 'patna' (Case Insensitive): {validate_city_for_dispatch('patna')}")
print(f"City 'Mumbai' (Valid database city): {validate_city_for_dispatch('Mumbai')}")
print(f"City 'Goa' (Goa/Whole state mapping): {validate_city_for_dispatch('Goa')}")
print(f"City 'Bihar' (State name - Should be Rejected): {validate_city_for_dispatch('Bihar')}")
print(f"City 'Tamil Nadu' (State name - Should be Rejected): {validate_city_for_dispatch('Tamil Nadu')}")
print(f"City 'InvalidCityName' (Should be Rejected): {validate_city_for_dispatch('InvalidCityName')}")
print(f"City '  Lucknow   ' (Trailing/leading whitespace): {validate_city_for_dispatch('  Lucknow   ')}")

