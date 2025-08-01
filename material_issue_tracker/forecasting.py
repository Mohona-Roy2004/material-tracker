import pandas as pd
from sklearn.linear_model import LinearRegression
import numpy as np

def prepare_forecast_data(df):
    """
    Groups data by month, sums quantities, and creates a numeric time index.
    """
    df['Issue Date'] = pd.to_datetime(df['Issue Date'], errors='coerce')
    df = df.dropna(subset=['Issue Date'])

    monthly = df.groupby(df['Issue Date'].dt.to_period('M')).sum(numeric_only=True)['Quantity'].reset_index()
    monthly.columns = ['Month', 'Quantity']
    monthly['Month'] = pd.to_datetime(monthly['Month'].astype(str))
    monthly['Month_Num'] = (monthly['Month'] - monthly['Month'].min()).dt.days

    return monthly


def generate_forecast(monthly_df, periods=3):
    """
    Uses linear regression to forecast future quantities.
    """
    if monthly_df.empty or len(monthly_df) < 2:
        # Not enough data to forecast
        return pd.DataFrame({
            'Month': [],
            'Predicted Quantity': []
        })

    X = monthly_df[['Month_Num']]
    y = monthly_df['Quantity']

    model = LinearRegression()
    model.fit(X, y)

    last_num = monthly_df['Month_Num'].max()
    future_nums = np.array([last_num + (30 * (i + 1)) for i in range(periods)]).reshape(-1, 1)
    predictions = model.predict(future_nums)

    future_months = [monthly_df['Month'].max() + pd.DateOffset(months=i+1) for i in range(periods)]
    forecast_df = pd.DataFrame({
        'Month': future_months,
        'Predicted Quantity': predictions.round(2)
    })

    return forecast_df
