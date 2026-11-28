
import os
import pandas as pd
import numpy as np

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DATA_DIR = os.path.join(BASE_DIR, "data")


class FinancialHealthScorer:

    def __init__(self):
        self.income = pd.read_csv(
            os.path.join(DATA_DIR, "income_data.csv")
        )

        self.expenses = pd.read_csv(
            os.path.join(DATA_DIR, "cleaned_expenses.csv")
        )

    def calculate_score(self):

        self.income["Date"] = pd.to_datetime(
            self.income["Date"]
        )

        self.expenses["Date"] = pd.to_datetime(
            self.expenses["Date"]
        )

        self.income["Amount"] = pd.to_numeric(
            self.income["Amount"], errors="coerce"
        ).abs()

        self.expenses["Amount"] = pd.to_numeric(
            self.expenses["Amount"], errors="coerce"
        ).abs()

        # Only paycheck transactions count as income
        paycheck = self.income[
            self.income["Category"].astype(str).str.strip().str.lower()
            == "paycheck"
        ]

        monthly_income = paycheck.groupby(
            paycheck["Date"].dt.to_period("M")
        )["Amount"].sum()

        monthly_expenses = self.expenses.groupby(
            self.expenses["Date"].dt.to_period("M")
        )["Amount"].sum()

        monthly = pd.concat(
            [monthly_income, monthly_expenses], axis=1
        )

        monthly.columns = ["Income", "Expenses"]
        monthly = monthly.fillna(0)

        monthly["Savings"] = (
            monthly["Income"] - monthly["Expenses"]
        )

        valid = monthly[monthly["Income"] > 0].copy()

        if valid.empty:
            raise ValueError("No paycheck income records found")

        valid["Savings_Rate"] = (
            valid["Savings"] / valid["Income"] * 100
        )

        average_rate = valid["Savings_Rate"].mean()

        if average_rate < 0:
            score = 0
            assessment = "Expenses meet or exceed income"

        elif average_rate < 10:
            score = 25
            assessment = "Low savings rate"

        elif average_rate < 20:
            score = 50
            assessment = "Moderate savings rate"

        elif average_rate < 30:
            score = 75
            assessment = "Good savings rate"

        else:
            score = 100
            assessment = "Strong savings rate"

        return {
            "average_savings_rate": round(float(average_rate), 2),
            "financial_health_score": score,
            "assessment": assessment,
            "monthly_summary": monthly.round(2).to_dict("index")
        }


if __name__ == "__main__":

    scorer = FinancialHealthScorer()

    result = scorer.calculate_score()

    print("Average Savings Rate:",
          result["average_savings_rate"], "%")

    print("Financial Health Score:",
          result["financial_health_score"], "/100")

    print("Assessment:", result["assessment"])
