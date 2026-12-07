"""Download Kohinoor Transaction History Details. Logic lives in api_transactions.py."""
import api_transactions

if __name__ == "__main__":
    api_transactions.use_portal("kohinoor")
    api_transactions.main()
