"""Simple interactive grade system.

This script reads numeric scores (0-100) from the user and prints a letter
grade (A-E). The original file had multiple syntax and logic issues; this
version fixes them while keeping behavior simple and interactive.
"""


def grade_from_score(score):
    """Return letter grade for numeric score (0-100) using integer ranges.

    This implementation converts the (possibly float) score to an int and
    checks membership in range() objects. Note: converting with int() will
    truncate toward zero (e.g. 89.9 -> 89). If you prefer different
    rounding semantics use round() or math.floor/ceil explicitly.
    """
    s = int(score)
    if s in range(90, 101):
        return "A"
    elif s in range(80, 90):
        return "B"
    elif s in range(70, 80):
        return "C"
    elif s in range(60, 70):
        return "D"
    else:
        return "E"


def main():
    """Main grade system loop"""
    print("=" * 50)
    print("         GRADE SYSTEM")
    print("=" * 50)

    while True:
        try:
            print()
            raw = input("Enter the score (0-100) or 'exit' to quit: ").strip()
            if raw.lower() == 'exit':
                print("Exiting grade system. Goodbye!")
                break

            score = float(raw)

            if score < 0 or score > 100:
                print("Error: Score must be between 0 and 100.")
                continue

            letter = grade_from_score(score)
            print(f"Score: {score} -> Grade: {letter}")

        except ValueError:
            print("Error: Invalid input. Please enter a numeric score or 'exit' to quit.")
        except Exception as e:
            # General catch-all to avoid crashing; print error and continue.
            print(f"An unexpected error occurred: {e}")


if __name__ == "__main__":
    main()





