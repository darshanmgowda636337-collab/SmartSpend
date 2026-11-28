
import os
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DATA_PATH = os.path.join(
    BASE_DIR, "data", "cleaned_expenses.csv"
)


class SpendingAnalyzer:

    def __init__(self):
        self.data = pd.read_csv(DATA_PATH)

    def analyze(self):

        category_spending = (
            self.data.groupby("Category")["Amount"]
            .sum()
            .sort_values(ascending=False)
        )

        total = category_spending.sum()

        percentages = (
            category_spending / total * 100
        )

        return {
            "total_spending": round(float(total), 2),
            "highest_category": category_spending.idxmax(),
            "lowest_category": category_spending.idxmin(),
            "category_spending": category_spending.round(2).to_dict(),
            "category_percentages": percentages.round(2).to_dict()
        }


if __name__ == "__main__":

    analyzer = SpendingAnalyzer()

    result = analyzer.analyze()

    print("SPENDING ANALYSIS")
    print("Total:", result["total_spending"])
    print("Highest:", result["highest_category"])
    print("Lowest:", result["lowest_category"])

    print("\nCategory Spending:")
    for category, amount in result["category_spending"].items():
        print(category, ":", amount)
