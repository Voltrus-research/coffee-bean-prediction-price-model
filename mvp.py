import warnings; warnings.filterwarnings("ignore")
import numpy as np, pandas as pd
import yfinance as yf, requests
from statsmodels.tsa.stattools import adfuller
from statsmodels.tsa.arima.model import ARIMA
from statsmodels.graphics.tsaplots import plot_acf, plot_pacf
from sklearn.metrics import mean_absolute_percentage_error
import matplotlib.pyplot as plt

# --- 1. Load one price series + one exogenous variable ---
price  = yf.download("KC=F", start="2015-01-01", end="2025-12-31",
                     progress=False, auto_adjust=True)["Close"]
price  = price.resample("MS").last().squeeze()
usdbrl = yf.download("BRL=X", start="2015-01-01", end="2025-12-31",
                     progress=False, auto_adjust=True)["Close"]
usdbrl = usdbrl.resample("MS").mean().squeeze()

# --- 2. Test stationarity (report this in the write-up) ---
adf_price = adfuller(price.dropna())
print(f"ADF on price:  statistic={adf_price[0]:.3f}  p={adf_price[1]:.3f}")
adf_ret   = adfuller(price.pct_change().dropna())
print(f"ADF on returns: statistic={adf_ret[0]:.3f}  p={adf_ret[1]:.3f}")

# --- 3. Look at ACF/PACF (saves a figure for the write-up) ---
fig, axes = plt.subplots(1, 2, figsize=(11, 3))
plot_acf(price.diff().dropna(),  ax=axes[0])
plot_pacf(price.diff().dropna(), ax=axes[1])
fig.tight_layout(); fig.savefig("acf_pacf.png", dpi=120)

# --- 4. Fit ARIMA (d=1 because ADF says price is non-stationary) ---
train = price[price.index < "2025-01-01"]
test  = price[price.index >= "2025-01-01"]

model = ARIMA(train, order=(1, 1, 1)).fit()
forecast = model.forecast(steps=len(test))
forecast.index = test.index

# --- 5. Compare to naive ---
naive = test.shift(1).fillna(train.iloc[-1])
print(f"\nARIMA(1,1,1) MAPE : {mean_absolute_percentage_error(test, forecast):.2%}")
print(f"Naive        MAPE : {mean_absolute_percentage_error(test, naive):.2%}")