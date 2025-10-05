from flask import Flask, render_template, request
import pandas as pd
from datetime import datetime

app = Flask(__name__)  # <-- fixed here

# Load Excel file once
df = pd.read_excel("BRANCH.xlsx")

# Clean column names
df.columns = df.columns.str.strip()

# Ensure BR CODE is string with leading zeros
df["BR CODE"] = df["BR CODE"].astype(str).str.zfill(3)

def calculate_age(dob_str):
    try:
        # Try parsing DOB string in format dd.mm.yyyy or ISO format yyyy-mm-dd
        try:
            dob = datetime.strptime(dob_str, "%d.%m.%Y")
        except ValueError:
            dob = datetime.strptime(dob_str, "%Y-%m-%d")
        today = datetime.today()
        age = today.year - dob.year - ((today.month, today.day) < (dob.month, dob.day))
        return age
    except Exception as e:
        print(f"Error parsing DOB: {e}")
        return None

@app.route("/", methods=["GET", "POST"])
def home():
    branch_names = df["BR NAME"].dropna().unique().tolist()
    if request.method == "POST":
        branch_code = request.form.get("branch_code")
        branch_name = request.form.get("branch_name")

        if branch_code and branch_name:
            branch_code = branch_code.zfill(3)
            if "BR CODE" not in df.columns or "BR NAME" not in df.columns:
                return render_template("result.html", rows=None, error="Required columns not found in Excel")
            filtered = df[(df["BR CODE"] == branch_code) & (df["BR NAME"].str.contains(branch_name, case=False, na=False))]
        elif branch_name:
            if "BR NAME" not in df.columns:
                return render_template("result.html", branch_name=branch_name, rows=None, error="BR NAME column not found in Excel")
            filtered = df[df["BR NAME"].str.contains(branch_name, case=False, na=False)]
        elif branch_code:
            branch_code = branch_code.zfill(3)
            if "BR CODE" not in df.columns:
                return render_template("result.html", branch_code=branch_code, rows=None, error="BR CODE column not found in Excel")
            filtered = df[df["BR CODE"] == branch_code]
        else:
            return render_template("result.html", rows=None, error="Please enter either branch code or branch name")

        if filtered.empty:
            return render_template("result.html", rows=None, error="No records found")

        rows = filtered.to_dict(orient="records")
        return render_template("result.html", rows=rows, error=None)

    return render_template("index.html", branch_names=branch_names)

@app.route("/submit_user_info", methods=["POST"])
def submit_user_info():
    user_info = {
        "user_name": request.form.get("user_name"),
        "dob": request.form.get("dob"),
        "gender": request.form.get("gender"),
        "mobile": request.form.get("mobile"),
        "email": request.form.get("email"),
        "job_type": request.form.get("job_type"),
        "revenue": int(request.form.get("revenue").replace(',', '')),
        "branch_code": request.form.get("branch_code"),
        "branch_name": request.form.get("branch_name"),
    }

    # Calculate age from DOB
    age = calculate_age(user_info["dob"])
    user_info["age"] = age
    print(f"User age calculated: {age}")

    # Load branch data to get category
    branch_category = None
    if "BR CODE" in df.columns and "CATEGORY\n(P&D)" in df.columns:
        filtered = df[df["BR CODE"] == user_info["branch_code"]]
        if not filtered.empty:
            branch_category = filtered.iloc[0]["CATEGORY\n(P&D)"]

    # Suggest product based on revenue, category, and age
    suggested_product = None
    product_features = None

    mahila_suggested_products = []
    mahila_product_features = []

    if branch_category and user_info["revenue"]:
        # Load product features from the corresponding sheet based on category
        category_sheet = ' '.join(word.capitalize() for word in branch_category.strip().split())  # e.g., Metro, Urban, Semi Urban, Rural
        print(f"Category sheet: {category_sheet}, Revenue: {user_info['revenue']}, Gender: {user_info['gender']}, Age: {age}")

        # If senior citizen (age > 60), load senior citizen variant products
        if age is not None and age > 60:
            try:
                senior_df = pd.read_excel("senior citizen variant.xlsx", sheet_name=category_sheet, header=2)
                senior_df.columns = senior_df.columns.str.strip()
                print(f"Senior Citizen Variant columns: {senior_df.columns.tolist()}")
            except Exception as e:
                print(f"Error loading senior citizen variant.xlsx: {e}")
                senior_df = None

            # Suggest senior citizen product based on revenue and category
            if senior_df is not None:
                revenue = user_info["revenue"]
                suggested_product = None
                # Define revenue ranges for products by category
                revenue_ranges = {
                    "CUB UPAYOG": (90000, 100000),
                    "CUB  JEEVAN": (23000, 27000) if category_sheet in ["Metro", "Urban"] else (13000, 17000),
                    "CUB AASHIRVAD": (8000, 12000) if category_sheet in ["Metro", "Urban"] else (3000, 7000),
                }
                for product, (min_rev, max_rev) in revenue_ranges.items():
                    if min_rev <= revenue <= max_rev and product in senior_df.columns:
                        suggested_product = product
                        product_features = senior_df[["FEATURES", product]].dropna(subset=[product]).to_dict(orient="records")
                        break
        else:
            # Existing product suggestion logic for age <= 60
            try:
                product_df = pd.read_excel("sb variant.xlsx", sheet_name=category_sheet, header=2)
                product_df.columns = product_df.columns.str.strip()
                print(f"SB Variant columns: {product_df.columns.tolist()}")
            except Exception as e:
                print(f"Error loading sb variant.xlsx: {e}")
                product_df = None

            # Normalize category sheet name for Mahila variant.xlsx (remove spaces)
            mahila_category_sheet = category_sheet.replace(" ", "")
            try:
                xls = pd.ExcelFile("Mahila variant.xlsx")
                print(f"Mahila variant sheets: {xls.sheet_names}")
                if mahila_category_sheet in xls.sheet_names:
                    mahila_df = pd.read_excel(xls, sheet_name=mahila_category_sheet, header=2)
                    mahila_df.columns = mahila_df.columns.str.strip()
                    print(f"Mahila Variant columns: {mahila_df.columns.tolist()}")
                else:
                    print(f"Sheet {mahila_category_sheet} not found in Mahila variant.xlsx")
                    mahila_df = None
            except Exception as e:
                print(f"Error loading Mahila variant.xlsx: {e}")
                mahila_df = None

            # Suggest sb variant product
            if category_sheet in ["Metro", "Urban"]:
                if 9000 <= user_info["revenue"] <= 11000:
                    suggested_product = "CUB SAMRUDHI"
                elif 18000 <= user_info["revenue"] <= 30000:
                    suggested_product = "CUB ANANTHAM"
                elif 70000 <= user_info["revenue"] <= 150000:
                    suggested_product = "CUB VRIDDHI"
                elif 180000 <= user_info["revenue"] <= 250000:
                    suggested_product = "CUB NIDHI"
                elif 450000 <= user_info["revenue"] <= 550000:
                    suggested_product = "CUB LABH"
            elif category_sheet == "Semi Urban":
                if 6000 <= user_info["revenue"] <= 8000:
                    suggested_product = "CUB SAMRUDHI"
                elif 13000 <= user_info["revenue"] <= 17000:
                    suggested_product = "CUB ANANTHAM"
                elif 70000 <= user_info["revenue"] <= 150000:
                    suggested_product = "CUB VRIDDHI"
                elif 180000 <= user_info["revenue"] <= 250000:
                    suggested_product = "CUB NIDHI"
                elif 450000 <= user_info["revenue"] <= 550000:
                    suggested_product = "CUB LABH"
            elif category_sheet == "Rural":
                if 3000 <= user_info["revenue"] <= 7000:
                    suggested_product = "CUB SAMRUDHI"
                elif 8000 <= user_info["revenue"] <= 12000:
                    suggested_product = "CUB ANANTHAM"
                elif 70000 <= user_info["revenue"] <= 150000:
                    suggested_product = "CUB VRIDDHI"
                elif 180000 <= user_info["revenue"] <= 250000:
                    suggested_product = "CUB NIDHI"
                elif 450000 <= user_info["revenue"] <= 550000:
                    suggested_product = "CUB LABH"

            if suggested_product and product_df is not None and suggested_product in product_df.columns:
                # Extract features for the suggested product including FEATURES column
                product_features = product_df[["FEATURES", suggested_product]].dropna(subset=[suggested_product]).to_dict(orient="records")

            # Additional Mahila variant products for female users with revenue <= 120000
            if user_info["gender"].lower() == "female" and user_info["revenue"] <= 120000:
                if mahila_df is not None:
                    # Define Mahila products and their revenue ranges by category
                    mahila_products = {
                        "Cub Pink": (80000, 120000),
                        "Cub Swarna": (20000, 27000) if category_sheet in ["Metro", "Urban"] else (13000, 17000),
                        "Cub Bharathi": (8000, 12000) if category_sheet in ["Metro", "Urban"] else (3000, 6000),
                    }
                    for product_name, (min_rev, max_rev) in mahila_products.items():
                        print(f"Checking Mahila product {product_name} for revenue {user_info['revenue']} in range {min_rev}-{max_rev}")
                        print(f"Mahila columns: {mahila_df.columns.tolist()}")
                        if min_rev <= user_info["revenue"] <= max_rev:
                            product_name_upper = product_name.strip().upper()
                            if product_name_upper in mahila_df.columns:
                                print(f"Adding Mahila product {product_name}")
                                mahila_suggested_products.append(product_name)
                                features = mahila_df[["FEATURES", product_name_upper]].dropna().to_dict(orient="records")
                                normalized_product_name = product_name.strip().upper()
                                print(f"Feature keys for product {product_name}: {features[0].keys() if features else 'No features'}")
                                mahila_product_features.append({"product": product_name, "features": features, "normalized_key": normalized_product_name})
                            else:
                                print(f"Product {product_name} not found in Mahila variant columns")

    print(f"Revenue: {user_info['revenue']}, Suggested Product: {suggested_product}, Mahila Products: {mahila_suggested_products}")

    return render_template(
        "product_suggestion.html",
        user_name=user_info["user_name"],
        suggested_product=suggested_product,
        product_features=product_features,
        mahila_suggested_products=mahila_suggested_products,
        mahila_product_features=mahila_product_features,
        user_gender=user_info["gender"],
        user_age=age,
        branch_category=branch_category,
    )

if __name__ == "__main__":  # <-- fixed here too
    app.run(debug=True)
