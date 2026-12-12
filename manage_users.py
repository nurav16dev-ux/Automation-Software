"""Add and manage the people who can sign in to the hub. Run manage_users.bat on this PC.

Passwords are typed here (hidden) and stored only as secure hashes in PostgreSQL.
Each person sets up their own 2-step verification the first time they sign in.
"""
from getpass import getpass
from pathlib import Path
import sys

BASE = Path(__file__).resolve().parent
sys.path.append(str(BASE / "hub_deps"))
from dotenv import load_dotenv  # noqa: E402

load_dotenv(BASE / ".env")
import hub_auth  # noqa: E402


def ask_password():
    while True:
        first = getpass(f"New password (at least {hub_auth.MIN_PASSWORD_LENGTH} characters, letters and numbers): ")
        problem = hub_auth.password_problem(first)
        if problem:
            print(" ", problem)
            continue
        if getpass("Type it again: ") != first:
            print("  The two passwords are different. Try again.")
            continue
        return first


def show_users():
    rows = hub_auth.list_users()
    if not rows:
        print("\nNo users yet.")
        return
    print(f"\n{'Username':<20}{'Role':<10}{'Active':<14}{'Email':<32}Last sign-in")
    for username, _name, role, active, _two_step, last, locked, email in rows:
        state = "yes" if active else "no"
        if locked:
            state += " (locked)"
        print(f"{username:<20}{role:<10}{state:<14}{(email or '- (needed for codes)'):<32}{str(last or '-')[:16]}")


def main():
    try:
        hub_auth.ensure_schema()
    except Exception as error:
        print("Could not reach PostgreSQL:", error.__class__.__name__)
        print("Start PostgreSQL and check the PG settings in .env, then run this again.")
        input("Press Enter to close.")
        return
    actions = {
        "1": "Show users",
        "2": "Add a user",
        "3": "Reset a password",
        "4": "Reset a user's 2-step verification (lost phone)",
        "5": "Turn a user off",
        "6": "Turn a user back on",
        "7": "Show recent activity",
        "8": "Set a user's email (sign-in codes go here)",
        "9": "Change a user's role (admin or employee)",
        "0": "Close",
    }
    while True:
        print("\nRupeeBiz Hub users")
        for key, label in actions.items():
            print(f"  {key}. {label}")
        choice = input("Choose: ").strip()
        try:
            if choice == "1":
                show_users()
            elif choice == "2":
                username = input("Username: ").strip()
                name = input("Full name (optional): ").strip() or None
                role = input("Role - type admin or employee [employee]: ").strip().lower() or "employee"
                email = input("Email for sign-in codes: ").strip() or None
                hub_auth.create_user(username, ask_password(), role, name, email)
                hub_auth.log_activity("User added (manage_users)", username=username, details={"role": role})
                print(f"Added {username}. They set up 2-step verification at their first sign-in.")
            elif choice == "3":
                username = input("Username: ").strip()
                hub_auth.reset_password(username, ask_password())
                hub_auth.log_activity("Password reset (manage_users)", username=username)
                print("Password changed. That user is signed out everywhere.")
            elif choice == "4":
                username = input("Username: ").strip()
                user = hub_auth.get_user(username)
                if not user:
                    raise ValueError("No such user.")
                print("They must choose a new password too.")
                hub_auth.reset_password(username, ask_password(), reset_two_step=True)
                hub_auth.log_activity("2-step reset (manage_users)", username=username)
                print("Done. They set up 2-step again at their next sign-in.")
            elif choice == "5":
                username = input("Username: ").strip()
                hub_auth.set_active(username, False)
                hub_auth.log_activity("User turned off (manage_users)", username=username)
                print("Turned off and signed out.")
            elif choice == "6":
                username = input("Username: ").strip()
                hub_auth.set_active(username, True)
                hub_auth.log_activity("User turned on (manage_users)", username=username)
                print("Turned on.")
            elif choice == "7":
                for row in reversed(hub_auth.recent_activity(30)):
                    print(f"{row['at'][:19]}  {row['username'] or '-':<16} {row['status'] or '':<4} {row['action']}")
            elif choice == "8":
                username = input("Username: ").strip()
                email = input("Email for sign-in codes: ").strip()
                hub_auth.set_email(username, email)
                hub_auth.log_activity("Email changed (manage_users)", username=username)
                print("Saved.")
            elif choice == "9":
                username = input("Username: ").strip()
                role = input("New role - type admin or employee: ").strip().lower()
                hub_auth.set_role(username, role)
                hub_auth.log_activity("Role changed (manage_users)", username=username, details={"role": role})
                print(f"{username} is now {role}. Refresh the hub page to see the change.")
            elif choice == "0":
                return
        except ValueError as error:
            print(" ", error)
        except Exception as error:  # e.g. username already taken
            print("  Could not do that:", str(error).splitlines()[0])


if __name__ == "__main__":
    main()
