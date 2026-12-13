from airline_system import (
    validate_airport_name_and_city,
    validate_airport_id,
    validate_city_for_dispatch,
    validate_full_name,
    validate_email_logic,
    validate_phone_logic,
    validate_password_strength,
    validate_pnr_logic
)

def run_tests():
    # 1. Full name validation
    assert validate_full_name("John Doe") is True
    assert validate_full_name("John2") is False
    assert validate_full_name("Very Long Name Indeed Wow") is True
    assert validate_full_name("Adele") is True
    assert validate_full_name("John") is True
    assert validate_full_name("Armstrong") is True
    assert validate_full_name("Lachschmidt") is True
    assert validate_full_name("Jo") is False
    assert validate_full_name("Very Long Name Indeed Wow Yes Indeed") is False
    assert validate_full_name("J Doe") is False
    assert validate_full_name("Jo D") is False
    assert validate_full_name("John  Doe") is False
    assert validate_full_name(" John Doe") is False
    assert validate_full_name("John Doe ") is False
    assert validate_full_name("John D0e") is False
    assert validate_full_name("John Doe!") is False
    assert validate_full_name("asdf qwerty") is False
    assert validate_full_name("test user") is False
    assert validate_full_name("Aaaaaaa Doe") is False
    assert validate_full_name("John Bbbbb") is False
    assert validate_full_name("uqwwidshjl") is False
    assert validate_full_name("asdfghjkl") is False
    assert validate_full_name("zxcvbnm") is False
    assert validate_full_name("aeiouaeiou") is False

    # 2. Email validation
    assert validate_email_logic("abcd12@mail.com") is True
    assert validate_email_logic("abc12@mail.com") is False
    assert validate_email_logic("abcd@mail.xyz") is False
    assert validate_email_logic("abcd" + "a"*25 + "@m.com") is False

    # 3. Phone validation
    assert validate_phone_logic("1234567890") is True
    assert validate_phone_logic("123456789a") is False

    # 4. Password validation 
    assert validate_password_strength("Strong1!")[0] is True
    assert validate_password_strength("weak")[0] is False
    assert validate_password_strength("NoSpecial1")[0] is False

    # 5. PNR validation
    assert validate_pnr_logic("ABC123456") is True
    assert validate_pnr_logic("000000000") is False

    # 6. Airport name and city validation
    assert validate_airport_name_and_city("Jaiprakash Narayan International Airport", "Patna")[0] is True
    assert validate_airport_name_and_city("jaiprakash narayan international airport", "patna")[0] is True
    assert validate_airport_name_and_city("Dabolim Airport", "Whole state")[0] is True
    assert validate_airport_name_and_city("Dabolim", "Whole state")[0] is True
    assert validate_airport_name_and_city("Dabolim Airport", "Goa")[0] is False
    assert validate_airport_name_and_city("Nonexistent Airport", "Patna")[0] is False

    # 7. Airport ID validation
    assert validate_airport_id("BIH001", "Bihar") is True
    assert validate_airport_id("bih001", "Bihar") is True
    assert validate_airport_id("AND123", "Andaman and Nicobar Islands") is True
    assert validate_airport_id("TAM999", "Tamil Nadu") is True
    assert validate_airport_id("BIH000", "Bihar") is False
    assert validate_airport_id("DEL01", "Delhi") is False
    assert validate_airport_id("BOM1234", "Maharashtra") is False
    assert validate_airport_id("XXX001", "Bihar") is False

    # 8. Flight Dispatch City Validation
    assert validate_city_for_dispatch("Patna") is True
    assert validate_city_for_dispatch("patna") is True
    assert validate_city_for_dispatch("Mumbai") is True
    assert validate_city_for_dispatch("mumbai") is True
    assert validate_city_for_dispatch("Goa") is True
    assert validate_city_for_dispatch("goa") is True
    assert validate_city_for_dispatch("Bihar") is False
    assert validate_city_for_dispatch("Tamil Nadu") is False
    assert validate_city_for_dispatch("InvalidCityName") is False
    assert validate_city_for_dispatch("  Lucknow   ") is True

    print("ALL ASSERTION TESTS PASSED SUCCESSFULLY!")

if __name__ == "__main__":
    run_tests()
