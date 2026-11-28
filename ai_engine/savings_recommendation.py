
import os
import pandas as pd

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DATA_PATH = os.path.join(
    BASE_DIR, "data", "cleaned_expenses.csv"
)

FLEXIBLE_CATEGORIES = [
    "Restaurants",
    "Shopping",
    "Fast Food",
    "Coffee Shops",
    "Entertainment",
    "Movies & Dvds",
    "Music",
    "Alcohol & Bars"
]


class SavingsRecommender:

    def __init__(self):
        self.data = pd.read_csv(DATA_PATH)

    def generate_recommendations(self):

        category_spending = (
            self.data.groupby("Category")["Amount"].sum()
        )

        recommendations = []
        total_savings = 0

        for category in FLEXIBLE_CATEGORIES:

            if category in category_spending.index:

                spending = float(category_spending[category])
                savings = spending * 0.10

                total_savings += savings

                recommendations.append({
                    "category": category,
                    "current_spending": round(spending, 2),
                    "potential_savings": round(savings, 2),
                    "recommendation": (
                        f"Review {category} spending and "
                        "consider a 10% reduction if practical."
                    )
                })

        return {
            "recommendations": recommendations,
            "total_potential_savings": round(total_savings, 2)
        }


if __name__ == "__main__":

    recommender = SavingsRecommender()

    result = recommender.generate_recommendations()

    for item in result["recommendations"]:
        print(item)

    print(
        "Total Potential Savings:",
        result["total_potential_savings"]
    )
