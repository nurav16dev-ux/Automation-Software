"""Download InstantRecharge24 Recharge Report (Search Requests). Logic lives in api_transactions.py."""
import api_transactions

if __name__ == "__main__":
    api_transactions.use_portal("instant")
    api_transactions.main()
