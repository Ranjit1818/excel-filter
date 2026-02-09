import pandas as pd 


df = pd.read_excel(
    "unclean_employee_data.xlsx",
    usecols=["Name", "Address", "JoinDate(mixed formats)"],
    dtype={
        "Name": "string",
        "Address": "string",
        # leave JoinDate as object/string for flexible parsing
    },
    engine="openpyxl"
)


df["JoinDate(mixed formats)"] = pd.to_datetime(
    df["JoinDate(mixed formats)"],
    errors = "coerce",
    dayfirst = True
)

df["JoinDate(mixed formats)"] = df["JoinDate(mixed formats)"].dt.strftime("%d/%m/%Y")

df.dropna(subset=["Name","Address"], inplace=True)

df.drop_duplicates(inplace=True)

df.to_excel("cleaned_data.xlsx",index=False, engine="openpyxl")



