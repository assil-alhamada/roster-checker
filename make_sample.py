import pandas as pd

days = ["Sat", "Sun", "Mon", "Tue", "Wed", "Thu", "Fri"]

roster = {
    "Ali":    ["M", "M", "M", "M", "M", "OFF", "OFF"],
    "Sara":   ["M", "M", "M", "M", "OFF", "OFF", "M"],
    "Omar":   ["OFF", "M", "M", "M", "M", "M", "OFF"],
    "Noor":   ["M", "OFF", "OFF", "M", "M", "M", "M"],
    "Hassan": ["E", "E", "E", "X", "E", "OFF", "OFF"],
    "Lina":   ["E", "E", "OFF", "E", "e", "E", "OFF"],
    "Yousef": ["OFF", "E", "E", "E", "E", "E", "OFF"],
    "Mariam": ["E", "OFF", "E", "E", "OFF", "E", "E"],
    "Dana":   ["E", "OFF", "OFF", "E", "E", "E", "E"],
    "Khaled": ["N", "N", "N", "N", "N", "N", "N"],
    "Reem":   ["N", "N", "OFF", "OFF", "N", "N", "N"],
    "Fahad":  ["OFF", "N", "N", "N", "N", "OFF", "N"],
}

df = pd.DataFrame.from_dict(roster, orient="index", columns=days)
df.index.name = "Employee"
df.to_excel("roster.xlsx", sheet_name="Roster")
print("Done: roster.xlsx created")
