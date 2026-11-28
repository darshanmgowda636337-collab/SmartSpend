
import os
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DATA_PATH = os.path.join(
    BASE_DIR, "data", "cleaned_expenses.csv"
)

OUTPUT_PATH = os.path.join(
    BASE_DIR, "budget_recommendations.csv"
)


class BudgetRecommender:

    def __init__(self):
        self.data = pd.read_csv(DATA_PATH)

        self.data["Date"] = pd.to_datetime(
            self.data["Date"]
        )

        self.data["Amount"] = pd.to_numeric(
            self.data["Amount"], errors="coerce"
        ).abs()

    def generate_budget(self):

        self.data["Month"] = (
            self.data["Date"].dt.to_period("M")
        )

        monthly_category = (
            self.data.groupby(["Month", "Category"])["Amount"]
            .sum()
            .reset_index()
        )

        average_spending = (
            monthly_category.groupby("Category")["Amount"]
            .mean()
            .sort_values(ascending=False)
        )

        result = pd.DataFrame({
            "Category": average_spending.index,
            "Average_Monthly_Spending": average_spending.values
        })

        result["Suggested_Budget"] = (
            result["Average_Monthly_Spending"] * 1.10
        )

        result["Potential_Extra_Spending"] = (
            result["Average_Monthly_Spending"] * 0.10
        )

        result = result.round(2)

        result.to_csv(OUTPUT_PATH, index=False)

        return {
            "budget": result.to_dict("records"),
            "total_average_spending": round(
                float(result["Average_Monthly_Spending"].sum()), 2
            ),
            "total_suggested_budget": round(
                float(result["Suggested_Budget"].sum()), 2
            ),
            "saved_file": OUTPUT_PATH
        }


if __name__ == "__main__":

    recommender = BudgetRecommender()

    result = recommender.generate_budget()

    print("BUDGET RECOMMENDATIONS")

    print(
        "Total Average Monthly Spending:",
        result["total_average_spending"]
    )

    print(
        "Total Suggested Budget:",
        result["total_suggested_budget"]
    )

    print("\nCategory-wise Budget:")

    for item in result["budget"]:
        print(item)
