
import os
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DATA_PATH = os.path.join(
    BASE_DIR, "data", "cleaned_expenses.csv"
)

class ExpensePredictor:

    def __init__(self):
        self.data = pd.read_csv(DATA_PATH)
        self.data["Date"] = pd.to_datetime(self.data["Date"])

    def predict_next_month(self):

        self.data["Month"] = (
            self.data["Date"].dt.to_period("M")
        )

        monthly = (
            self.data.groupby("Month")["Amount"]
            .sum()
            .sort_index()
        )

        average = monthly.mean()

        return {
            "average_monthly_expense": round(float(average), 2),
            "predicted_next_month_expense": round(float(average), 2)
        }


if __name__ == "__main__":

    predictor = ExpensePredictor()

    result = predictor.predict_next_month()

    print("Monthly Expense Prediction")
    print(result)
