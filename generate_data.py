"""
Run once to generate house_price_data.xlsx
"""
import numpy as np
import pandas as pd

np.random.seed(42)
N = 1000

locations = ["Mumbai", "Delhi", "Bangalore", "Hyderabad", "Chennai", "Pune", "Kolkata", "Ahmedabad"]
location_multiplier = {
    "Mumbai": 2.5, "Delhi": 2.1, "Bangalore": 1.9, "Hyderabad": 1.6,
    "Chennai": 1.5, "Pune": 1.4, "Kolkata": 1.2, "Ahmedabad": 1.1
}
furnishing_opts = ["Unfurnished", "Semi-Furnished", "Fully-Furnished"]
furnishing_mult = {"Unfurnished": 1.0, "Semi-Furnished": 1.08, "Fully-Furnished": 1.18}

house_ids = [f"H{str(i+1).zfill(4)}" for i in range(N)]
areas = np.random.randint(400, 4500, size=N)
bedrooms = np.random.choice([1, 2, 3, 4, 5], size=N, p=[0.1, 0.25, 0.35, 0.2, 0.1])
bathrooms = np.clip(bedrooms - np.random.choice([0, 1], size=N, p=[0.6, 0.4]), 1, 5)
locs = np.random.choice(locations, size=N)
ages = np.random.randint(0, 30, size=N)
parkings = np.random.choice([0, 1, 2], size=N, p=[0.2, 0.55, 0.25])
furnishings = np.random.choice(furnishing_opts, size=N, p=[0.3, 0.4, 0.3])

prices = []
for i in range(N):
    base = areas[i] * 4500  # base price per sqft in INR
    loc_mult = location_multiplier[locs[i]]
    bed_add = bedrooms[i] * 150000
    bath_add = bathrooms[i] * 80000
    park_add = parkings[i] * 120000
    furn_mult = furnishing_mult[furnishings[i]]
    age_disc = max(0, 1 - ages[i] * 0.008)
    noise = np.random.normal(1, 0.07)
    price = int((base * loc_mult + bed_add + bath_add + park_add) * furn_mult * age_disc * noise)
    price = max(500000, price)  # floor 5 lakh
    prices.append(price)

df = pd.DataFrame({
    "house_id": house_ids,
    "area_sqft": areas,
    "bedrooms": bedrooms,
    "bathrooms": bathrooms,
    "location": locs,
    "age_years": ages,
    "parking": parkings,
    "furnishing": furnishings,
    "price": prices,
})

df.to_excel("house_price_data.xlsx", index=False)
print(f"Dataset written: {len(df)} rows")
print(df.head())
