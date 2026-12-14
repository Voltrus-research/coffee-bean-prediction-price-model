## Results — 2025 out-of-sample forecast

![Coffee C 2025 forecast vs actual](coffee_mvp_2025.png)

| Model | MAPE (2025) |
|---|---|
| Naive (last month's price) | **9.91%** |
| ARIMA(1,1,1) | 15.06% |

**Finding:** The naive baseline outperforms ARIMA. The ADF test (p = 0.803 on price, p = 0.000 on returns) shows the price series is non-stationary — a near-random walk — so last month's price is a strong predictor. Beating it requires supply-side information (weather, exports, freight), which is the next step (ARIMAX)

<img width="1184" height="534" alt="image" src="https://github.com/user-attachments/assets/40d7ac61-9c9c-461f-b629-ed54f6d9033c" />
