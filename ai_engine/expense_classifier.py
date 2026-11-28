
import os
import joblib

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
MODEL_PATH = os.path.join(
    BASE_DIR, "models", "expense_classifier_v2.pkl"
)

# Keyword-based category rules
RULES = {
    "Utilities": [
        "electricity", "water bill", "utility bill",
        "power bill", "gas bill"
    ],
    "Gas & Fuel": [
        "petrol", "fuel station", "diesel",
        "gas station"
    ],
    "Mobile Phone": [
        "mobile recharge", "phone recharge",
        "mobile bill", "phone bill"
    ],
    "Groceries": [
        "grocery", "groceries", "supermarket",
        "vegetables"
    ],
    "Shopping": [
        "amazon", "shopping", "clothing",
        "online shopping"
    ],
    "Restaurants": [
        "restaurant", "dining", "dinner",
        "lunch"
    ],
    "Coffee Shops": [
        "starbucks", "coffee shop", "cafe"
    ],
    "Television": [
        "netflix", "television", "tv subscription"
    ],
    "Mortgage & Rent": [
        "mortgage", "house rent", "rent payment"
    ]
}


class ExpenseClassifier:

    def __init__(self):
        if not os.path.exists(MODEL_PATH):
            raise FileNotFoundError("Expense model not found")

        self.model = joblib.load(MODEL_PATH)

    def predict(self, description):

        text = description.lower().strip()

        # First check keyword rules
        for category, keywords in RULES.items():

            for keyword in keywords:

                if keyword in text:
                    return {
                        "description": description,
                        "category": category,
                        "confidence": 100.0,
                        "method": "keyword_rule"
                    }

        # If no keyword matches, use ML model
        prediction = self.model.predict([description])[0]

        probabilities = self.model.predict_proba(
            [description]
        )[0]

        confidence = max(probabilities) * 100

        return {
            "description": description,
            "category": prediction,
            "confidence": round(float(confidence), 2),
            "method": "machine_learning"
        }


if __name__ == "__main__":

    classifier = ExpenseClassifier()

    examples = [
        "Electricity bill payment",
        "Petrol station payment",
        "Mobile recharge",
        "Amazon online shopping",
        "Grocery store purchase",
        "Coffee at Starbucks"
    ]

    for example in examples:
        print(classifier.predict(example))
