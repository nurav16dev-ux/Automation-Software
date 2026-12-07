"""Download rrrecharge.org Recharge Report. Logic lives in api_transactions.py."""
import api_transactions

if __name__ == "__main__":
    api_transactions.use_portal("rr")
    api_transactions.main()
