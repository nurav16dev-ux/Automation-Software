"""Download A2Z Transaction History Details. Logic lives in api_transactions.py."""
import api_transactions

if __name__ == "__main__":
    api_transactions.use_portal("a2z")
    api_transactions.main()
