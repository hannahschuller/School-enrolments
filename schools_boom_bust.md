# Schools - which are seeing a boom, which are going bust?

Using school enrolment data from 2009-2025, the relative growth and decline of schools can be explored.

Index:
1. Data prep
2. Overview analysis
3. Case study examples
4. Cohort analysis/consequences
5. Attaching geography for export/interactives


Sources:

ACARA: enrolments by grade for every school type & school location data (https://www.acara.edu.au/contact-us/acara-data-access)

ABS: Shapefiles for local government areas, remoteness areas, suburbs and localities (https://www.acara.edu.au/contact-us/acara-data-access)

### 1. Data prep


```python
# load packages
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import warnings

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")
```


```python
# load school enrolment
file_path = "/Users/hannah/Downloads/Enrolments by Grade 2008-2025.xlsx"

df = pd.read_excel(
    file_path,
    sheet_name="EnrolmentsByGrade 2008-2025"
)
```


```python
# load school locations
school_locations = pd.read_excel(
    "/Users/hannah/Downloads/School Location 2026.xlsx",
    sheet_name=1
)
```


```python
# check
print("Rows:", len(df))
print("Unique schools:", df["ACARA SML ID"].nunique())
print("Years:", df["Calendar Year"].min(), "to", df["Calendar Year"].max())
df.head()
```

    Rows: 170894
    Unique schools: 10378
    Years: 2008 to 2025





<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>Calendar Year</th>
      <th>ACARA SML ID</th>
      <th>Location AGE ID</th>
      <th>School AGE ID</th>
      <th>School Name</th>
      <th>Suburb</th>
      <th>State</th>
      <th>Postcode</th>
      <th>School Sector</th>
      <th>School Type</th>
      <th>...</th>
      <th>Year 10 Enrolments</th>
      <th>Year 11 Offered</th>
      <th>Year 11 Enrolments</th>
      <th>Year 12 Offered</th>
      <th>Year 12 Enrolments</th>
      <th>Primary Ungraded Offered</th>
      <th>Primary Ungraded Enrolments</th>
      <th>Secondary Ungraded Offered</th>
      <th>Secondary Ungraded Enrolments</th>
      <th>Total Enrolments</th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>0</th>
      <td>2025</td>
      <td>40000</td>
      <td>40003.0</td>
      <td>3.0</td>
      <td>Corpus Christi Catholic School</td>
      <td>Bellerive</td>
      <td>TAS</td>
      <td>7018</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>...</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>413</td>
    </tr>
    <tr>
      <th>1</th>
      <td>2024</td>
      <td>40000</td>
      <td>40003.0</td>
      <td>3.0</td>
      <td>Corpus Christi Catholic School</td>
      <td>Bellerive</td>
      <td>TAS</td>
      <td>7018</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>...</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>410</td>
    </tr>
    <tr>
      <th>2</th>
      <td>2023</td>
      <td>40000</td>
      <td>40003.0</td>
      <td>3.0</td>
      <td>Corpus Christi Catholic School</td>
      <td>Bellerive</td>
      <td>TAS</td>
      <td>7018</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>...</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>413</td>
    </tr>
    <tr>
      <th>3</th>
      <td>2022</td>
      <td>40000</td>
      <td>40003.0</td>
      <td>3.0</td>
      <td>Corpus Christi Catholic School</td>
      <td>Bellerive</td>
      <td>TAS</td>
      <td>7018</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>...</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>407</td>
    </tr>
    <tr>
      <th>4</th>
      <td>2021</td>
      <td>40000</td>
      <td>40003.0</td>
      <td>3.0</td>
      <td>Corpus Christi Catholic School</td>
      <td>Bellerive</td>
      <td>TAS</td>
      <td>7018</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>...</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>0</td>
      <td>NaN</td>
      <td>408</td>
    </tr>
  </tbody>
</table>
<p>5 rows × 45 columns</p>
</div>




```python
# cleaning
drop_cols = [
    "Location AGE ID",
    "School AGE ID",
    "Campus Type",
    "Rolled Reporting Description",
    "Two years before Year 1 Enrolments",
    "One year before Year 1 Enrolments",
]

drop_cols += [col for col in df.columns if "Offered" in col]

df = df.drop(columns=drop_cols)

df = df[df["School Type"] != "Special"]

df = df[df["Calendar Year"] >= 2009].copy()
```


```python
# school dictionary
details = (
    df[df["Calendar Year"] == 2025]
    .drop_duplicates("ACARA SML ID")
    [["ACARA SML ID", "School Name", "Suburb", "State", "Postcode",
      "School Sector", "School Type"]]
)
```


```python
# add location info (remoteness, capital city vs rest of state)
capitals = r"^(Sydney|Melbourne|Brisbane|Adelaide|Perth|Hobart|Darwin|Australian Capital Territory)"

loc = school_locations[["ACARA SML ID", "Latitude", "Longitude",
                 "ABS Remoteness Area Name", "Statistical Area 4 Name"]].drop_duplicates("ACARA SML ID")
loc["Area"] = np.where(
    loc["Statistical Area 4 Name"].str.contains(capitals, na=False),
    "Capital city", "Rest of state",
)

df = df.merge(loc, on="ACARA SML ID", how="left")
print("Rows with no location:", df["Latitude"].isna().sum())
```

    Rows with no location: 2839


    /var/folders/rz/rr6ytzhx5gl60f1v1tbc67xm0000gn/T/ipykernel_8914/1198472855.py:7: UserWarning: This pattern is interpreted as a regular expression, and has match groups. To actually get the groups, use str.extract.
      loc["Statistical Area 4 Name"].str.contains(capitals, na=False),


### 2. Overview analysis

- How have total enrolments changed over time? (line chart)
- How does this vary by sector?
- What is the typical year-on-year enrolment change for schools across the country?
    - How does this vary by state?
    - How does this vary by remoteness?
    - How does this vary by metropolitan versus suburb?
- What is the typical year-on-year enrolment change for each school sector? (line chart)
- Which schools have seen the biggest decline in enrolment over?
- Which schools have seen the biggest growth in enrolment over time?
- What are some case studies (ideally schools close to one another)


```python
# How have total enrolments changed over time?
sector_totals = (
    df.groupby(["Calendar Year", "School Sector"])["Total Enrolments"]
    .sum()
    .unstack()
)

ax = sector_totals.plot(figsize=(10, 5), linewidth=2)
ax.set_title("Total enrolments by school sector, 2008–2025", loc="left")
ax.set_ylabel("Students")
ax.set_xlabel("")
ax.yaxis.set_major_formatter(lambda x, _: f"{x/1e6:.1f}m")
```


    
![png](output_10_0.png)
    



```python
# How does this vary by sector? (Same as abv but % change)
by_sector = df.groupby(["Calendar Year", "School Sector"])["Total Enrolments"].sum().unstack()

ax = by_sector.div(1e6).plot(figsize=(10, 5), linewidth=2)
ax.set_title("Enrolments by sector, 2009–2025", loc="left")
ax.set_ylabel("Students (millions)")
ax.set_xlabel("")

pd.DataFrame({
    "2009": by_sector.loc[2009],
    "2025": by_sector.loc[2025],
    "% change": ((by_sector.loc[2025] / by_sector.loc[2009] - 1) * 100).round(1),
})
```




<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>2009</th>
      <th>2025</th>
      <th>% change</th>
    </tr>
    <tr>
      <th>School Sector</th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>Catholic</th>
      <td>649169</td>
      <td>773294</td>
      <td>19.1</td>
    </tr>
    <tr>
      <th>Government</th>
      <td>2275885</td>
      <td>2617443</td>
      <td>15.0</td>
    </tr>
    <tr>
      <th>Independent</th>
      <td>527910</td>
      <td>747901</td>
      <td>41.7</td>
    </tr>
  </tbody>
</table>
</div>




    
![png](output_11_1.png)
    



```python
# What is the typical year-on-year enrolment change for schools across the country?
MIN_SIZE = 50

yoy = df.sort_values(["ACARA SML ID", "Calendar Year"]).copy()
g = yoy.groupby("ACARA SML ID")
yoy["prev_enrol"] = g["Total Enrolments"].shift()
yoy["prev_year"] = g["Calendar Year"].shift()

yoy = yoy[(yoy["Calendar Year"] - yoy["prev_year"] == 1) & (yoy["prev_enrol"] >= MIN_SIZE)]
yoy["pct_change"] = (yoy["Total Enrolments"] / yoy["prev_enrol"] - 1) * 100

schools = yoy.groupby("ACARA SML ID").agg(
    first_year=("prev_year", "min"),
    last_year=("Calendar Year", "max"),
    first_enrol=("prev_enrol", "first"),
    last_enrol=("Total Enrolments", "last"),
    years=("pct_change", "count"),
)

# schools still open in 2025, with at least 5 years of changes
schools = schools[(schools["last_year"] == 2025) & (schools["years"] >= 5)]

n = schools["last_year"] - schools["first_year"]
schools["avg_yearly_pct"] = (((schools["last_enrol"] / schools["first_enrol"]) ** (1 / n) - 1) * 100).round(1)
schools["change"] = schools["last_enrol"] - schools["first_enrol"]

info = df[df["Calendar Year"] == 2025].drop_duplicates("ACARA SML ID").set_index("ACARA SML ID")[
    ["School Name", "Suburb", "State", "School Sector", "School Type",
     "ABS Remoteness Area Name", "Area", "Latitude", "Longitude"]
]
schools = schools.join(info)

LOW_Q, HIGH_Q = 0.10, 0.90   # normal = the middle 80% of schools

low, high = schools["avg_yearly_pct"].quantile([LOW_Q, HIGH_Q])
print(f"Normal range: {low:.1f}% to {high:.1f}% a year")
print("Median school:", schools["avg_yearly_pct"].median(), "% a year")

schools["label"] = np.select(
    [schools["avg_yearly_pct"] > high, schools["avg_yearly_pct"] < low],
    ["Above normal", "Below normal"],
    default="Normal",
)

schools["label"].value_counts()
```

    Normal range: -2.5% to 4.5% a year
    Median school: 0.3 % a year


    /var/folders/rz/rr6ytzhx5gl60f1v1tbc67xm0000gn/T/ipykernel_8914/2791528902.py:10: SettingWithCopyWarning: 
    A value is trying to be set on a copy of a slice from a DataFrame.
    Try using .loc[row_indexer,col_indexer] = value instead
    
    See the caveats in the documentation: https://pandas.pydata.org/pandas-docs/stable/user_guide/indexing.html#returning-a-view-versus-a-copy
      yoy["pct_change"] = (yoy["Total Enrolments"] / yoy["prev_enrol"] - 1) * 100





<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th>label</th>
      <th>Above normal</th>
      <th>Below normal</th>
      <th>Normal</th>
    </tr>
    <tr>
      <th>School Sector</th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>Catholic</th>
      <td>8.1</td>
      <td>9.0</td>
      <td>82.8</td>
    </tr>
    <tr>
      <th>Government</th>
      <td>7.5</td>
      <td>11.3</td>
      <td>81.2</td>
    </tr>
    <tr>
      <th>Independent</th>
      <td>25.2</td>
      <td>3.9</td>
      <td>70.9</td>
    </tr>
  </tbody>
</table>
</div>




```python
## How does this vary by school sector? (% of schools)
def by_group(col):
    return pd.crosstab(schools[col], schools["label"], normalize="index").mul(100).round(1)

by_group("School Sector")
```




<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th>label</th>
      <th>Above normal</th>
      <th>Below normal</th>
      <th>Normal</th>
    </tr>
    <tr>
      <th>School Sector</th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>Catholic</th>
      <td>8.1</td>
      <td>9.0</td>
      <td>82.8</td>
    </tr>
    <tr>
      <th>Government</th>
      <td>7.5</td>
      <td>11.3</td>
      <td>81.2</td>
    </tr>
    <tr>
      <th>Independent</th>
      <td>25.2</td>
      <td>3.9</td>
      <td>70.9</td>
    </tr>
  </tbody>
</table>
</div>




```python
## How does this vary by state?
by_group("State")
```




<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th>label</th>
      <th>Above normal</th>
      <th>Below normal</th>
      <th>Normal</th>
    </tr>
    <tr>
      <th>State</th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>ACT</th>
      <td>13.8</td>
      <td>3.1</td>
      <td>83.1</td>
    </tr>
    <tr>
      <th>NSW</th>
      <td>7.5</td>
      <td>7.5</td>
      <td>85.0</td>
    </tr>
    <tr>
      <th>NT</th>
      <td>4.5</td>
      <td>14.3</td>
      <td>81.2</td>
    </tr>
    <tr>
      <th>QLD</th>
      <td>10.5</td>
      <td>10.3</td>
      <td>79.2</td>
    </tr>
    <tr>
      <th>SA</th>
      <td>6.2</td>
      <td>11.2</td>
      <td>82.6</td>
    </tr>
    <tr>
      <th>TAS</th>
      <td>4.6</td>
      <td>13.9</td>
      <td>81.4</td>
    </tr>
    <tr>
      <th>VIC</th>
      <td>12.6</td>
      <td>12.7</td>
      <td>74.7</td>
    </tr>
    <tr>
      <th>WA</th>
      <td>12.6</td>
      <td>9.4</td>
      <td>78.0</td>
    </tr>
  </tbody>
</table>
</div>




```python
## How does this vary by remoteness?
by_group("ABS Remoteness Area Name")
```




<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th>label</th>
      <th>Above normal</th>
      <th>Below normal</th>
      <th>Normal</th>
    </tr>
    <tr>
      <th>ABS Remoteness Area Name</th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>Inner Regional</th>
      <td>7.3</td>
      <td>11.2</td>
      <td>81.5</td>
    </tr>
    <tr>
      <th>Major Cities</th>
      <td>12.0</td>
      <td>7.5</td>
      <td>80.5</td>
    </tr>
    <tr>
      <th>Outer Regional</th>
      <td>5.3</td>
      <td>17.7</td>
      <td>77.0</td>
    </tr>
    <tr>
      <th>Remote</th>
      <td>3.5</td>
      <td>17.1</td>
      <td>79.4</td>
    </tr>
    <tr>
      <th>Very Remote</th>
      <td>2.0</td>
      <td>15.4</td>
      <td>82.6</td>
    </tr>
  </tbody>
</table>
</div>




```python
## How does this vary by city/not city?
by_group("Area")
```




<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th>label</th>
      <th>Above normal</th>
      <th>Below normal</th>
      <th>Normal</th>
    </tr>
    <tr>
      <th>Area</th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>Capital city</th>
      <td>12.0</td>
      <td>8.2</td>
      <td>79.8</td>
    </tr>
    <tr>
      <th>Rest of state</th>
      <td>7.4</td>
      <td>11.9</td>
      <td>80.7</td>
    </tr>
  </tbody>
</table>
</div>




```python
# What is the typical year-on-year enrolment change for each school sector? 
sector_yoy = yoy.groupby(["Calendar Year", "School Sector"])["pct_change"].median().unstack()

ax = sector_yoy.plot(figsize=(10, 5), linewidth=2)
ax.axhline(0, color="grey", linewidth=0.8)
ax.set_title("Median year-on-year enrolment change by sector", loc="left")
ax.set_ylabel("% change on previous year")
ax.set_xlabel("")
```




    Text(0.5, 0, '')




    
![png](output_17_1.png)
    



```python
# Which schools have seen the biggest decline in enrolment over? (bottom and top 20% by av yrly change)
low20, high20 = schools["avg_yearly_pct"].quantile([0.20, 0.80])
print(f"Bottom 20%: below {low20:.1f}% a year | Top 20%: above {high20:.1f}% a year")

schools["new_school"] = schools["first_year"] > schools["first_year"].min()

show = ["School Name", "Suburb", "State", "School Sector", "School Type",
        "first_year", "new_school", "first_enrol", "last_enrol", "change", "avg_yearly_pct"]

bottom20 = schools[schools["avg_yearly_pct"] <= low20].sort_values("avg_yearly_pct")
top20 = schools[schools["avg_yearly_pct"] >= high20].sort_values("avg_yearly_pct", ascending=False)

print("Bottom 20%:", len(bottom20), "schools | Top 20%:", len(top20), "schools")
print("New schools in top 20%:", top20["new_school"].sum())
```

    Bottom 20%: below -1.5% a year | Top 20%: above 2.4% a year
    Bottom 20%: 1619 schools | Top 20%: 1619 schools
    New schools in top 20%: 391





<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>School Name</th>
      <th>Suburb</th>
      <th>State</th>
      <th>School Sector</th>
      <th>School Type</th>
      <th>first_year</th>
      <th>new_school</th>
      <th>first_enrol</th>
      <th>last_enrol</th>
      <th>change</th>
      <th>avg_yearly_pct</th>
    </tr>
    <tr>
      <th>ACARA SML ID</th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>52670</th>
      <td>Southern Cross School of Distance Education</td>
      <td>East Ballina</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Combined</td>
      <td>2018.0</td>
      <td>True</td>
      <td>626.0</td>
      <td>79</td>
      <td>-547.0</td>
      <td>-25.6</td>
    </tr>
    <tr>
      <th>52672</th>
      <td>Finigan School of Distance Education</td>
      <td>Queanbeyan</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Combined</td>
      <td>2019.0</td>
      <td>True</td>
      <td>366.0</td>
      <td>84</td>
      <td>-282.0</td>
      <td>-21.8</td>
    </tr>
    <tr>
      <th>41302</th>
      <td>Kambora Public School</td>
      <td>Davidson</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>208.0</td>
      <td>32</td>
      <td>-176.0</td>
      <td>-11.0</td>
    </tr>
    <tr>
      <th>40259</th>
      <td>Sunrise Christian School Fullarton</td>
      <td>Fullarton</td>
      <td>SA</td>
      <td>Independent</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>986.0</td>
      <td>175</td>
      <td>-811.0</td>
      <td>-10.2</td>
    </tr>
    <tr>
      <th>44971</th>
      <td>Sherbourne Primary School</td>
      <td>Briar Hill</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>266.0</td>
      <td>64</td>
      <td>-202.0</td>
      <td>-8.5</td>
    </tr>
    <tr>
      <th>42363</th>
      <td>North East Public School of Distance Education</td>
      <td>Port Macquarie</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>179.0</td>
      <td>45</td>
      <td>-134.0</td>
      <td>-8.3</td>
    </tr>
    <tr>
      <th>52898</th>
      <td>Pinnacle Academic College</td>
      <td>Kallangur</td>
      <td>QLD</td>
      <td>Independent</td>
      <td>Primary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>165.0</td>
      <td>109</td>
      <td>-56.0</td>
      <td>-8.0</td>
    </tr>
    <tr>
      <th>43724</th>
      <td>OneSchool Global NSW - Sydney</td>
      <td>Oatlands</td>
      <td>NSW</td>
      <td>Independent</td>
      <td>Combined</td>
      <td>2009.0</td>
      <td>False</td>
      <td>1053.0</td>
      <td>283</td>
      <td>-770.0</td>
      <td>-7.9</td>
    </tr>
    <tr>
      <th>44678</th>
      <td>Hurstbridge Primary School</td>
      <td>Hurstbridge</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>503.0</td>
      <td>141</td>
      <td>-362.0</td>
      <td>-7.6</td>
    </tr>
    <tr>
      <th>45216</th>
      <td>Darrang Primary School</td>
      <td>Knoxfield</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>226.0</td>
      <td>64</td>
      <td>-162.0</td>
      <td>-7.6</td>
    </tr>
    <tr>
      <th>45820</th>
      <td>Our Lady Help of Christians School</td>
      <td>Eltham</td>
      <td>VIC</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>276.0</td>
      <td>79</td>
      <td>-197.0</td>
      <td>-7.5</td>
    </tr>
    <tr>
      <th>45944</th>
      <td>Ss Peter &amp; Paul's School</td>
      <td>Doncaster East</td>
      <td>VIC</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>200.0</td>
      <td>60</td>
      <td>-140.0</td>
      <td>-7.2</td>
    </tr>
    <tr>
      <th>48467</th>
      <td>East Narrogin Primary School</td>
      <td>Narrogin</td>
      <td>WA</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>280.0</td>
      <td>85</td>
      <td>-195.0</td>
      <td>-7.2</td>
    </tr>
    <tr>
      <th>47730</th>
      <td>St Peter Chanel Primary School</td>
      <td>The Gap</td>
      <td>QLD</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>414.0</td>
      <td>129</td>
      <td>-285.0</td>
      <td>-7.0</td>
    </tr>
    <tr>
      <th>50482</th>
      <td>Cape York Aboriginal Australian Academy</td>
      <td>Hope Vale</td>
      <td>QLD</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2012.0</td>
      <td>True</td>
      <td>369.0</td>
      <td>146</td>
      <td>-223.0</td>
      <td>-6.9</td>
    </tr>
    <tr>
      <th>45334</th>
      <td>Peter Lalor Secondary College</td>
      <td>Lalor</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>318.0</td>
      <td>101</td>
      <td>-217.0</td>
      <td>-6.9</td>
    </tr>
    <tr>
      <th>47676</th>
      <td>Holy Family Primary School</td>
      <td>Indooroopilly</td>
      <td>QLD</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>363.0</td>
      <td>118</td>
      <td>-245.0</td>
      <td>-6.8</td>
    </tr>
    <tr>
      <th>49491</th>
      <td>Hamilton Secondary College</td>
      <td>Mitchell Park</td>
      <td>SA</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>1879.0</td>
      <td>609</td>
      <td>-1270.0</td>
      <td>-6.8</td>
    </tr>
    <tr>
      <th>46709</th>
      <td>Ayr State School</td>
      <td>Ayr</td>
      <td>QLD</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>185.0</td>
      <td>60</td>
      <td>-125.0</td>
      <td>-6.8</td>
    </tr>
    <tr>
      <th>44673</th>
      <td>Upper Ferntree Gully Primary School</td>
      <td>Upper Ferntree Gully</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>244.0</td>
      <td>80</td>
      <td>-164.0</td>
      <td>-6.7</td>
    </tr>
  </tbody>
</table>
</div>




```python
# bottom
print("Bottom 20%:", len(bottom20),"schools")
bottom20[show].head(20)
```

    Bottom 20%: 1619 schools





<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>School Name</th>
      <th>Suburb</th>
      <th>State</th>
      <th>School Sector</th>
      <th>School Type</th>
      <th>first_year</th>
      <th>new_school</th>
      <th>first_enrol</th>
      <th>last_enrol</th>
      <th>change</th>
      <th>avg_yearly_pct</th>
    </tr>
    <tr>
      <th>ACARA SML ID</th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>52670</th>
      <td>Southern Cross School of Distance Education</td>
      <td>East Ballina</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Combined</td>
      <td>2018.0</td>
      <td>True</td>
      <td>626.0</td>
      <td>79</td>
      <td>-547.0</td>
      <td>-25.6</td>
    </tr>
    <tr>
      <th>52672</th>
      <td>Finigan School of Distance Education</td>
      <td>Queanbeyan</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Combined</td>
      <td>2019.0</td>
      <td>True</td>
      <td>366.0</td>
      <td>84</td>
      <td>-282.0</td>
      <td>-21.8</td>
    </tr>
    <tr>
      <th>41302</th>
      <td>Kambora Public School</td>
      <td>Davidson</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>208.0</td>
      <td>32</td>
      <td>-176.0</td>
      <td>-11.0</td>
    </tr>
    <tr>
      <th>40259</th>
      <td>Sunrise Christian School Fullarton</td>
      <td>Fullarton</td>
      <td>SA</td>
      <td>Independent</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>986.0</td>
      <td>175</td>
      <td>-811.0</td>
      <td>-10.2</td>
    </tr>
    <tr>
      <th>44971</th>
      <td>Sherbourne Primary School</td>
      <td>Briar Hill</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>266.0</td>
      <td>64</td>
      <td>-202.0</td>
      <td>-8.5</td>
    </tr>
    <tr>
      <th>42363</th>
      <td>North East Public School of Distance Education</td>
      <td>Port Macquarie</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>179.0</td>
      <td>45</td>
      <td>-134.0</td>
      <td>-8.3</td>
    </tr>
    <tr>
      <th>52898</th>
      <td>Pinnacle Academic College</td>
      <td>Kallangur</td>
      <td>QLD</td>
      <td>Independent</td>
      <td>Primary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>165.0</td>
      <td>109</td>
      <td>-56.0</td>
      <td>-8.0</td>
    </tr>
    <tr>
      <th>43724</th>
      <td>OneSchool Global NSW - Sydney</td>
      <td>Oatlands</td>
      <td>NSW</td>
      <td>Independent</td>
      <td>Combined</td>
      <td>2009.0</td>
      <td>False</td>
      <td>1053.0</td>
      <td>283</td>
      <td>-770.0</td>
      <td>-7.9</td>
    </tr>
    <tr>
      <th>44678</th>
      <td>Hurstbridge Primary School</td>
      <td>Hurstbridge</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>503.0</td>
      <td>141</td>
      <td>-362.0</td>
      <td>-7.6</td>
    </tr>
    <tr>
      <th>45216</th>
      <td>Darrang Primary School</td>
      <td>Knoxfield</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>226.0</td>
      <td>64</td>
      <td>-162.0</td>
      <td>-7.6</td>
    </tr>
    <tr>
      <th>45820</th>
      <td>Our Lady Help of Christians School</td>
      <td>Eltham</td>
      <td>VIC</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>276.0</td>
      <td>79</td>
      <td>-197.0</td>
      <td>-7.5</td>
    </tr>
    <tr>
      <th>45944</th>
      <td>Ss Peter &amp; Paul's School</td>
      <td>Doncaster East</td>
      <td>VIC</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>200.0</td>
      <td>60</td>
      <td>-140.0</td>
      <td>-7.2</td>
    </tr>
    <tr>
      <th>48467</th>
      <td>East Narrogin Primary School</td>
      <td>Narrogin</td>
      <td>WA</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>280.0</td>
      <td>85</td>
      <td>-195.0</td>
      <td>-7.2</td>
    </tr>
    <tr>
      <th>47730</th>
      <td>St Peter Chanel Primary School</td>
      <td>The Gap</td>
      <td>QLD</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>414.0</td>
      <td>129</td>
      <td>-285.0</td>
      <td>-7.0</td>
    </tr>
    <tr>
      <th>50482</th>
      <td>Cape York Aboriginal Australian Academy</td>
      <td>Hope Vale</td>
      <td>QLD</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2012.0</td>
      <td>True</td>
      <td>369.0</td>
      <td>146</td>
      <td>-223.0</td>
      <td>-6.9</td>
    </tr>
    <tr>
      <th>45334</th>
      <td>Peter Lalor Secondary College</td>
      <td>Lalor</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>318.0</td>
      <td>101</td>
      <td>-217.0</td>
      <td>-6.9</td>
    </tr>
    <tr>
      <th>47676</th>
      <td>Holy Family Primary School</td>
      <td>Indooroopilly</td>
      <td>QLD</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>363.0</td>
      <td>118</td>
      <td>-245.0</td>
      <td>-6.8</td>
    </tr>
    <tr>
      <th>49491</th>
      <td>Hamilton Secondary College</td>
      <td>Mitchell Park</td>
      <td>SA</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>1879.0</td>
      <td>609</td>
      <td>-1270.0</td>
      <td>-6.8</td>
    </tr>
    <tr>
      <th>46709</th>
      <td>Ayr State School</td>
      <td>Ayr</td>
      <td>QLD</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>185.0</td>
      <td>60</td>
      <td>-125.0</td>
      <td>-6.8</td>
    </tr>
    <tr>
      <th>44673</th>
      <td>Upper Ferntree Gully Primary School</td>
      <td>Upper Ferntree Gully</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2009.0</td>
      <td>False</td>
      <td>244.0</td>
      <td>80</td>
      <td>-164.0</td>
      <td>-6.7</td>
    </tr>
  </tbody>
</table>
</div>




```python
# top
print("New schools in top 20%:", top20["new_school"].sum())
top20[show].head(20)
```

    New schools in top 20%: 391





<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>School Name</th>
      <th>Suburb</th>
      <th>State</th>
      <th>School Sector</th>
      <th>School Type</th>
      <th>first_year</th>
      <th>new_school</th>
      <th>first_enrol</th>
      <th>last_enrol</th>
      <th>change</th>
      <th>avg_yearly_pct</th>
    </tr>
    <tr>
      <th>ACARA SML ID</th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>52896</th>
      <td>The BUSY School</td>
      <td>Cairns</td>
      <td>QLD</td>
      <td>Independent</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>52.0</td>
      <td>1780</td>
      <td>1728.0</td>
      <td>102.7</td>
    </tr>
    <tr>
      <th>52731</th>
      <td>Santa Sophia Catholic College (Primary)</td>
      <td>Gables</td>
      <td>NSW</td>
      <td>Catholic</td>
      <td>Primary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>57.0</td>
      <td>884</td>
      <td>827.0</td>
      <td>73.0</td>
    </tr>
    <tr>
      <th>52830</th>
      <td>Smalls Road Public School</td>
      <td>Ryde</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>55.0</td>
      <td>494</td>
      <td>439.0</td>
      <td>55.1</td>
    </tr>
    <tr>
      <th>52858</th>
      <td>Iona College Geelong</td>
      <td>Charlemont</td>
      <td>VIC</td>
      <td>Catholic</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>152.0</td>
      <td>1332</td>
      <td>1180.0</td>
      <td>54.4</td>
    </tr>
    <tr>
      <th>52640</th>
      <td>Santa Sophia Catholic College (Secondary)</td>
      <td>Gables</td>
      <td>NSW</td>
      <td>Catholic</td>
      <td>Secondary</td>
      <td>2019.0</td>
      <td>True</td>
      <td>78.0</td>
      <td>999</td>
      <td>921.0</td>
      <td>53.0</td>
    </tr>
    <tr>
      <th>52808</th>
      <td>Ripley Valley State Secondary College</td>
      <td>South Ripley</td>
      <td>QLD</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>154.0</td>
      <td>1268</td>
      <td>1114.0</td>
      <td>52.4</td>
    </tr>
    <tr>
      <th>52779</th>
      <td>Elevation Secondary College</td>
      <td>Craigieburn</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>146.0</td>
      <td>1177</td>
      <td>1031.0</td>
      <td>51.8</td>
    </tr>
    <tr>
      <th>52709</th>
      <td>Spring Mountain State School</td>
      <td>Spring Mountain</td>
      <td>QLD</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2019.0</td>
      <td>True</td>
      <td>78.0</td>
      <td>939</td>
      <td>861.0</td>
      <td>51.4</td>
    </tr>
    <tr>
      <th>52827</th>
      <td>Inner Sydney High School</td>
      <td>Surry Hills</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>147.0</td>
      <td>1161</td>
      <td>1014.0</td>
      <td>51.2</td>
    </tr>
    <tr>
      <th>52653</th>
      <td>Bob Hawke College</td>
      <td>Subiaco</td>
      <td>WA</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>272.0</td>
      <td>1972</td>
      <td>1700.0</td>
      <td>48.6</td>
    </tr>
    <tr>
      <th>52591</th>
      <td>Edgars Creek Secondary College</td>
      <td>Wollert</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2018.0</td>
      <td>True</td>
      <td>88.0</td>
      <td>1330</td>
      <td>1242.0</td>
      <td>47.4</td>
    </tr>
    <tr>
      <th>52490</th>
      <td>Alkimos College</td>
      <td>Alkimos</td>
      <td>WA</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>175.0</td>
      <td>1219</td>
      <td>1044.0</td>
      <td>47.4</td>
    </tr>
    <tr>
      <th>52699</th>
      <td>Preston High School</td>
      <td>Preston</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2019.0</td>
      <td>True</td>
      <td>126.0</td>
      <td>1275</td>
      <td>1149.0</td>
      <td>47.1</td>
    </tr>
    <tr>
      <th>52396</th>
      <td>St Anthony of Padua Catholic College</td>
      <td>Austral</td>
      <td>NSW</td>
      <td>Catholic</td>
      <td>Combined</td>
      <td>2018.0</td>
      <td>True</td>
      <td>104.0</td>
      <td>1539</td>
      <td>1435.0</td>
      <td>47.0</td>
    </tr>
    <tr>
      <th>52774</th>
      <td>Lucas Primary School</td>
      <td>Lucas</td>
      <td>VIC</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>79.0</td>
      <td>527</td>
      <td>448.0</td>
      <td>46.2</td>
    </tr>
    <tr>
      <th>52278</th>
      <td>Hammond Park Secondary College</td>
      <td>Hammond Park</td>
      <td>WA</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>169.0</td>
      <td>1069</td>
      <td>900.0</td>
      <td>44.6</td>
    </tr>
    <tr>
      <th>52802</th>
      <td>Fortitude Valley State Secondary College</td>
      <td>Fortitude Valley</td>
      <td>QLD</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>137.0</td>
      <td>822</td>
      <td>685.0</td>
      <td>43.1</td>
    </tr>
    <tr>
      <th>52721</th>
      <td>Bayanami Public School</td>
      <td>Parramatta</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Primary</td>
      <td>2019.0</td>
      <td>True</td>
      <td>78.0</td>
      <td>663</td>
      <td>585.0</td>
      <td>42.9</td>
    </tr>
    <tr>
      <th>52828</th>
      <td>Oran Park High School</td>
      <td>Oran Park</td>
      <td>NSW</td>
      <td>Government</td>
      <td>Secondary</td>
      <td>2020.0</td>
      <td>True</td>
      <td>279.0</td>
      <td>1579</td>
      <td>1300.0</td>
      <td>41.4</td>
    </tr>
    <tr>
      <th>51470</th>
      <td>St Luke's Catholic College (Secondary)</td>
      <td>Marsden Park</td>
      <td>NSW</td>
      <td>Catholic</td>
      <td>Secondary</td>
      <td>2019.0</td>
      <td>True</td>
      <td>119.0</td>
      <td>940</td>
      <td>821.0</td>
      <td>41.1</td>
    </tr>
  </tbody>
</table>
</div>




```python
# case studies (bottom 20/top 20% near by)
MAX_KM = 5
N_PAIRS = 20

coords = school_locations[["ACARA SML ID", "Latitude", "Longitude"]].drop_duplicates("ACARA SML ID")
cols = ["School Name", "Suburb", "State", "School Sector", "School Type",
        "new_school", "change", "avg_yearly_pct"]

def to_points(data):
    data = data[cols].reset_index().merge(coords, on="ACARA SML ID")
    return gpd.GeoDataFrame(
        data,
        geometry=gpd.points_from_xy(data["Longitude"], data["Latitude"]),
        crs="EPSG:4326",
    ).to_crs("EPSG:3577")   

down = to_points(bottom20)
up = to_points(top20)

pairs = gpd.sjoin_nearest(
    down, up,
    max_distance=MAX_KM * 1000,
    distance_col="metres_apart",
    lsuffix="down", rsuffix="up",
)
pairs["km_apart"] = (pairs["metres_apart"] / 1000).round(2)

best_pairs = (
    pairs.sort_values("km_apart")
    .head(N_PAIRS)
    [["km_apart",
      "School Name_down", "School Sector_down", "change_down", "avg_yearly_pct_down",
      "School Name_up", "School Sector_up", "change_up", "avg_yearly_pct_up",
      "Suburb_down", "State_down"]]
    .rename(columns=lambda c: c.replace("_down", " (declining)").replace("_up", " (growing)"))
    .reset_index(drop=True)
)

# cloesest pairs
best_pairs = (
    pairs.sort_values("km_apart")
    .head(N_PAIRS)
    .reset_index(drop=True)
    .rename(columns={
        "School Name_down": "declining_school",
        "School Sector_down": "declining_sector",
        "School Type_down": "declining_type",
        "avg_yearly_pct_down": "declining_avg_yearly_pct",
        "Suburb_down": "declining_suburb",
        "State_down": "declining_state",
        "School Name_up": "growing_school",
        "School Sector_up": "growing_sector",
        "School Type_up": "growing_type",
        "avg_yearly_pct_up": "growing_avg_yearly_pct",
        "Suburb_up": "growing_suburb",
        "State_up": "growing_state",
    })
    [["km_apart",
      "declining_school", "declining_sector", "declining_type",
      "declining_avg_yearly_pct", "declining_suburb", "declining_state",
      "growing_school", "growing_sector", "growing_type",
      "growing_avg_yearly_pct", "growing_suburb", "growing_state"]]
)

# print each pair
for i, p in best_pairs.iterrows():
    print(f"Pair {i + 1}: {p['km_apart']} km apart")
    print(f"  Declining: {p['declining_school']} ({p['declining_suburb']}, {p['declining_state']})")
    print(f"             {p['declining_sector']} | {p['declining_type']} | {p['declining_avg_yearly_pct']:+.1f}% a year")
    print(f"  Growing:   {p['growing_school']} ({p['growing_suburb']}, {p['growing_state']})")
    print(f"             {p['growing_sector']} | {p['growing_type']} | {p['growing_avg_yearly_pct']:+.1f}% a year")
    print()
```

    Pair 1: 0.0 km apart
      Declining: Marden Senior College (Marden, SA)
                 Government | Secondary | -6.5% a year
      Growing:   Open Access College (Marden, SA)
                 Government | Combined | +4.4% a year
    
    Pair 2: 0.05 km apart
      Declining: Dubbo School of Distance Education (Dubbo, NSW)
                 Government | Combined | -3.0% a year
      Growing:   Buninyong Public School (Dubbo, NSW)
                 Government | Primary | +4.6% a year
    
    Pair 3: 0.07 km apart
      Declining: O'Sullivan Beach Primary School (O'Sullivan Beach, SA)
                 Government | Primary | -4.7% a year
      Growing:   Southern Montessori School (O'Sullivan Beach, SA)
                 Independent | Combined | +6.7% a year
    
    Pair 4: 0.1 km apart
      Declining: Holy Family Primary School (Indooroopilly, QLD)
                 Catholic | Primary | -6.8% a year
      Growing:   Brigidine College (Indooroopilly, QLD)
                 Catholic | Combined | +3.1% a year
    
    Pair 5: 0.11 km apart
      Declining: Flemington Primary School (Flemington, VIC)
                 Government | Primary | -1.5% a year
      Growing:   Mount Alexander 7-12 College (Flemington, VIC)
                 Government | Secondary | +7.3% a year
    
    Pair 6: 0.12 km apart
      Declining: Bindjiroo Yaluk Community School (Richmond, VIC)
                 Government | Secondary | -2.5% a year
      Growing:   Richmond High School (Richmond, VIC)
                 Government | Secondary | +30.2% a year
    
    Pair 7: 0.13 km apart
      Declining: Windsor Public School (Windsor, NSW)
                 Government | Primary | -3.4% a year
      Growing:   St Matthew's Primary School (Windsor, NSW)
                 Catholic | Primary | +2.4% a year
    
    Pair 8: 0.14 km apart
      Declining: Braidwood Central School (Braidwood, NSW)
                 Government | Combined | -1.9% a year
      Growing:   St Bede's Primary School (Braidwood, NSW)
                 Catholic | Primary | +3.8% a year
    
    Pair 9: 0.14 km apart
      Declining: Darlington Primary School (Seacombe Gardens, SA)
                 Government | Primary | -1.6% a year
      Growing:   Stella Maris Parish School (Seacombe Gardens, SA)
                 Catholic | Primary | +3.6% a year
    
    Pair 10: 0.14 km apart
      Declining: Upwey High School (Upwey, VIC)
                 Government | Secondary | -2.7% a year
      Growing:   Upwey Primary School (Upwey, VIC)
                 Government | Primary | +2.7% a year
    
    Pair 11: 0.14 km apart
      Declining: Holy Family Catholic School (Parafield Gardens, SA)
                 Catholic | Primary | -2.3% a year
      Growing:   Garden College (Parafield Gardens, SA)
                 Independent | Combined | +13.2% a year
    
    Pair 12: 0.15 km apart
      Declining: Normanton State School (Normanton, QLD)
                 Government | Combined | -1.9% a year
      Growing:   Gulf Christian College (Normanton, QLD)
                 Independent | Combined | +5.9% a year
    
    Pair 13: 0.15 km apart
      Declining: Auburn Public School (Auburn, NSW)
                 Government | Primary | -1.9% a year
      Growing:   Al-Faisal College (Auburn, NSW)
                 Independent | Combined | +5.2% a year
    
    Pair 14: 0.15 km apart
      Declining: Nambucca Heads High School (Nambucca Heads, NSW)
                 Government | Secondary | -2.5% a year
      Growing:   Nambucca Valley Christian Community School (Nambucca Heads, NSW)
                 Independent | Combined | +16.2% a year
    
    Pair 15: 0.16 km apart
      Declining: Pascoe Vale Girls Secondary College (Pascoe Vale, VIC)
                 Government | Secondary | -4.2% a year
      Growing:   Westbreen Primary School (Pascoe Vale, VIC)
                 Government | Primary | +3.5% a year
    
    Pair 16: 0.16 km apart
      Declining: Golden Grove Lutheran Primary School (Wynn Vale, SA)
                 Independent | Primary | -1.5% a year
      Growing:   Wynn Vale School (Wynn Vale, SA)
                 Government | Primary | +3.0% a year
    
    Pair 17: 0.16 km apart
      Declining: All Saints College (Maitland, NSW)
                 Catholic | Secondary | -3.8% a year
      Growing:   St John the Baptist Primary School (Maitland, NSW)
                 Catholic | Primary | +2.6% a year
    
    Pair 18: 0.17 km apart
      Declining: Lilydale Primary School (Lilydale, VIC)
                 Government | Primary | -2.8% a year
      Growing:   St Patrick's School (Lilydale, VIC)
                 Catholic | Primary | +2.5% a year
    
    Pair 19: 0.17 km apart
      Declining: St Pius X Catholic School (Manning, WA)
                 Catholic | Primary | -1.5% a year
      Growing:   Manning Primary School (Manning, WA)
                 Government | Primary | +2.9% a year
    
    Pair 20: 0.17 km apart
      Declining: Central Sydney Intensive English High School (Alexandria, NSW)
                 Government | Secondary | -4.6% a year
      Growing:   Alexandria Park Community School (Alexandria, NSW)
                 Government | Combined | +9.2% a year
    


## NEEDS EDITING Cohort analysis - consequences of enrolment change

Will use assumption that typical secondary school class is 25 students


```python
# cohort analysis: secondary schools, classes of 25
CLASS_SIZE = 25
levels = range(7, 13)

sec = df[df["School Type"] == "Secondary"]

long = sec.melt(
    id_vars=["ACARA SML ID", "School Name", "State", "School Sector", "Calendar Year"],
    value_vars=[f"Year {i} Enrolments" for i in levels],
    var_name="level", value_name="students",
)
long["level"] = long["level"].str.extract(r"(\d+)").astype(int)
long = long[long["students"] > 0]

# the same cohort one year later 
nxt = long[["ACARA SML ID", "Calendar Year", "level", "students"]].copy()
nxt["Calendar Year"] -= 1
nxt["level"] -= 1

cohort = long.merge(nxt, on=["ACARA SML ID", "Calendar Year", "level"], suffixes=("_before", "_after"))
cohort = cohort.rename(columns={"Calendar Year": "year_before", "level": "level_before"})
cohort["year_after"] = cohort["year_before"] + 1
cohort["step"] = "Year " + cohort["level_before"].astype(str) + " to " + (cohort["level_before"] + 1).astype(str)

# enrolment change
cohort["change"] = cohort["students_after"] - cohort["students_before"]
cohort["pct_change"] = (cohort["change"] / cohort["students_before"] * 100).round(1)

# classes and average class size
cohort["classes_before"] = np.ceil(cohort["students_before"] / CLASS_SIZE).astype(int)
cohort["classes_after"] = np.ceil(cohort["students_after"] / CLASS_SIZE).astype(int)
cohort["class_change"] = cohort["classes_after"] - cohort["classes_before"]
cohort["avg_class_before"] = (cohort["students_before"] / cohort["classes_before"]).round(1)
cohort["avg_class_after"] = (cohort["students_after"] / cohort["classes_after"]).round(1)

print("Cohort steps:", len(cohort))
```

    Cohort steps: 102135



```python
# typical for each cohort step ?
cohort.groupby("step").agg(
    cohorts=("change", "count"),
    median_pct_change=("pct_change", "median"),
    lost_a_class=("class_change", lambda x: (x < 0).mean() * 100),
    gained_a_class=("class_change", lambda x: (x > 0).mean() * 100),
).round(1)
```




<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th></th>
      <th>cohorts</th>
      <th>median_pct_change</th>
      <th>lost_a_class</th>
      <th>gained_a_class</th>
    </tr>
    <tr>
      <th>step</th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>Year 10 to 11</th>
      <td>20475</td>
      <td>-10.2</td>
      <td>53.1</td>
      <td>7.2</td>
    </tr>
    <tr>
      <th>Year 11 to 12</th>
      <td>21270</td>
      <td>-13.5</td>
      <td>59.6</td>
      <td>1.3</td>
    </tr>
    <tr>
      <th>Year 7 to 8</th>
      <td>18303</td>
      <td>0.0</td>
      <td>10.0</td>
      <td>10.9</td>
    </tr>
    <tr>
      <th>Year 8 to 9</th>
      <td>21080</td>
      <td>-0.5</td>
      <td>13.1</td>
      <td>11.4</td>
    </tr>
    <tr>
      <th>Year 9 to 10</th>
      <td>21007</td>
      <td>-1.2</td>
      <td>16.8</td>
      <td>13.6</td>
    </tr>
  </tbody>
</table>
</div>




```python
# by sector, share of cohorts that lost a class at each step as %
cohort.pivot_table(
    index="step", columns="School Sector",
    values="class_change", aggfunc=lambda x: (x < 0).mean() * 100,
).round(1)
```




<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr style="text-align: right;">
      <th>School Sector</th>
      <th>Catholic</th>
      <th>Government</th>
      <th>Independent</th>
    </tr>
    <tr>
      <th>step</th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>Year 10 to 11</th>
      <td>50.3</td>
      <td>55.2</td>
      <td>33.1</td>
    </tr>
    <tr>
      <th>Year 11 to 12</th>
      <td>38.1</td>
      <td>67.7</td>
      <td>30.4</td>
    </tr>
    <tr>
      <th>Year 7 to 8</th>
      <td>9.8</td>
      <td>10.4</td>
      <td>5.2</td>
    </tr>
    <tr>
      <th>Year 8 to 9</th>
      <td>17.1</td>
      <td>12.2</td>
      <td>10.2</td>
    </tr>
    <tr>
      <th>Year 9 to 10</th>
      <td>20.4</td>
      <td>16.0</td>
      <td>12.7</td>
    </tr>
  </tbody>
</table>
</div>




```python
# over time, share of cohorts losing a class each year by sector
lost = cohort.groupby(["year_after", "School Sector"])["class_change"].apply(lambda x: (x < 0).mean() * 100).unstack()

ax = lost.plot(figsize=(10, 5), linewidth=2)
ax.set_title("Secondary cohorts that lost a class (classes of 25)", loc="left")
ax.set_ylabel("% of cohorts")
ax.set_xlabel("")
```




    Text(0.5, 0, '')




    
![png](output_26_1.png)
    



```python
# cohorts in bottom 20% and top 20% schools
cohort["group"] = np.select(
    [cohort["ACARA SML ID"].isin(bottom20.index), cohort["ACARA SML ID"].isin(top20.index)],
    ["Bottom 20%", "Top 20%"],
    default="Other",
)

cohort.groupby(["group", "step"]).agg(
    median_pct_change=("pct_change", "median"),
    lost_a_class=("class_change", lambda x: (x < 0).mean() * 100),
).round(1).unstack("group")
```




<div>
<style scoped>
    .dataframe tbody tr th:only-of-type {
        vertical-align: middle;
    }

    .dataframe tbody tr th {
        vertical-align: top;
    }

    .dataframe thead tr th {
        text-align: left;
    }

    .dataframe thead tr:last-of-type th {
        text-align: right;
    }
</style>
<table border="1" class="dataframe">
  <thead>
    <tr>
      <th></th>
      <th colspan="3" halign="left">median_pct_change</th>
      <th colspan="3" halign="left">lost_a_class</th>
    </tr>
    <tr>
      <th>group</th>
      <th>Bottom 20%</th>
      <th>Other</th>
      <th>Top 20%</th>
      <th>Bottom 20%</th>
      <th>Other</th>
      <th>Top 20%</th>
    </tr>
    <tr>
      <th>step</th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
      <th></th>
    </tr>
  </thead>
  <tbody>
    <tr>
      <th>Year 10 to 11</th>
      <td>-15.0</td>
      <td>-9.8</td>
      <td>-7.7</td>
      <td>57.7</td>
      <td>53.4</td>
      <td>47.9</td>
    </tr>
    <tr>
      <th>Year 11 to 12</th>
      <td>-18.8</td>
      <td>-12.8</td>
      <td>-11.2</td>
      <td>63.5</td>
      <td>58.7</td>
      <td>59.0</td>
    </tr>
    <tr>
      <th>Year 7 to 8</th>
      <td>-0.4</td>
      <td>0.0</td>
      <td>0.6</td>
      <td>11.0</td>
      <td>9.7</td>
      <td>10.3</td>
    </tr>
    <tr>
      <th>Year 8 to 9</th>
      <td>-1.1</td>
      <td>-0.6</td>
      <td>0.5</td>
      <td>14.0</td>
      <td>13.3</td>
      <td>11.6</td>
    </tr>
    <tr>
      <th>Year 9 to 10</th>
      <td>-2.2</td>
      <td>-1.2</td>
      <td>-0.4</td>
      <td>17.3</td>
      <td>16.9</td>
      <td>15.8</td>
    </tr>
  </tbody>
</table>
</div>



## Attaching geography for export/interactives


```python

```
