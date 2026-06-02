import re
import pandas as pd

df = pd.read_csv("data/HH_Restaurants.csv", encoding="latin1")

# Keep only the columns we need
df = df[["Name", "City", "ZipCode", "Menu_Item1", "Menu_Item2"]].copy()

# Fill missing menu values with empty strings
df["Menu_Item1"] = df["Menu_Item1"].fillna("")
df["Menu_Item2"] = df["Menu_Item2"].fillna("")

# Combine menu text
df["combined_menu"] = df["Menu_Item1"] + " and " + df["Menu_Item2"]

rows = []

for _, row in df.iterrows():
    text = row["combined_menu"]
    items = [item.strip() for item in re.split(r"\s+and\s+", text) if item.strip()]

    for item in items:
        rows.append({
            "restaurant_name": row["Name"],
            "city": row["City"],
            "zipcode": row["ZipCode"],
            "menu_item": item
        })

items_df = pd.DataFrame(rows)

# Conservative keyword lists
meat_keywords = [
    "chicken", "beef", "pork", "turkey", "shrimp", "crab", "tuna",
    "salmon", "fish", "steak", "lamb", "bacon", "ham", "scallops",
    "tilapia", "wahoo", "flounder", "snapper", "ahi", "pepperoni"
]

vegan_keywords = [
    "vegan", "tofu", "hummus", "lentil", "edamame", "black bean"
]

vegetarian_keywords = [
    "vegetarian", "omelet", "omelette", "egg", "cheese", "paneer",
    "yogurt", "feta", "goat cheese", "sour cream", "veggie burger",
    "veggie patty"
]

def classify_item(item):
    text = str(item).lower().strip()

    if any(word in text for word in meat_keywords):
        return "non-vegetarian"
    if any(word in text for word in vegan_keywords):
        return "vegan"
    if any(word in text for word in vegetarian_keywords):
        return "vegetarian"
    return "unknown"

items_df["diet_category"] = items_df["menu_item"].apply(classify_item)

# Save item-level classified data
items_df.to_csv("data/restaurant_items_classified.csv", index=False)

# Restaurant-level summary
restaurant_summary = (
    items_df.pivot_table(
        index=["restaurant_name", "city", "zipcode"],
        columns="diet_category",
        values="menu_item",
        aggfunc="count",
        fill_value=0
    )
    .reset_index()
)

for col in ["vegan", "vegetarian", "non-vegetarian", "unknown"]:
    if col not in restaurant_summary.columns:
        restaurant_summary[col] = 0

restaurant_summary["total_items"] = (
    restaurant_summary["vegan"]
    + restaurant_summary["vegetarian"]
    + restaurant_summary["non-vegetarian"]
    + restaurant_summary["unknown"]
)

restaurant_summary["vegan_ratio"] = restaurant_summary["vegan"] / restaurant_summary["total_items"]
restaurant_summary["vegetarian_friendly_ratio"] = (
    (restaurant_summary["vegan"] + restaurant_summary["vegetarian"])
    / restaurant_summary["total_items"]
)

# Create filtered sheets
vegan_restaurants = restaurant_summary[restaurant_summary["vegan"] > 0].copy()
vegetarian_restaurants = restaurant_summary[restaurant_summary["vegetarian"] > 0].copy()
non_vegetarian_restaurants = restaurant_summary[restaurant_summary["non-vegetarian"] > 0].copy()
unknown_restaurants = restaurant_summary[restaurant_summary["unknown"] > 0].copy()

# Save Excel workbook
output_file = "data/restaurant_categories.xlsx"

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    restaurant_summary.to_excel(writer, sheet_name="summary", index=False)
    vegan_restaurants.to_excel(writer, sheet_name="vegan_restaurants", index=False)
    vegetarian_restaurants.to_excel(writer, sheet_name="vegetarian_restaurants", index=False)
    non_vegetarian_restaurants.to_excel(writer, sheet_name="non_vegetarian_restaurants", index=False)
    unknown_restaurants.to_excel(writer, sheet_name="unknown_restaurants", index=False)

print(f"Excel workbook saved to {output_file}")