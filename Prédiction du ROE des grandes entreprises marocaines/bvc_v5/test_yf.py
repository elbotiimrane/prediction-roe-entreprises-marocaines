import yfinance as yf

def test_ticker(ticker):
    print(f"Testing {ticker} (yfinance)...")
    st = yf.Ticker(ticker)
    try:
        inc = st.financials
        print("Financials empty?", inc.empty if inc is not None else "None")
    except Exception as e:
        print("Financials error:", e)

test_ticker("ATW.CS")
test_ticker("BCP.CS")
test_ticker("IAM.CS")
