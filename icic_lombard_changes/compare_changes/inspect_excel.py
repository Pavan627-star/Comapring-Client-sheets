import pandas as pd

df = pd.read_excel("MST_VEHICLE_MODEL.xlsx")
print(df.head().to_markdown())
