# Amusement Park ABC — Excel Dashboard

This is my coursework write-up for the dashboard I built in Excel from the amusement park visit dataset. The charts sit on one sheet, and every number behind them is a formula on an analysis sheet, so the dashboard updates if the data changes.

The finished file is `KINGSwarrior.xlsx`. The original download is `Amusement_Park_ABC_DataSET.xlsx`. I left the original untouched and did all of the cleaning and charts in the new workbook.

## What I was trying to show

The dataset is one row per visit record for three parks (Nepal, China, and Singapore) from 1 January 2018 to 31 December 2023. I wanted one page that answers:

- Which park brings in the visitors, and which park brings in the money?
- Did footfall and revenue grow evenly across the six years?
- Did ticket prices stay flat, or did one year jump?
- Which months are busy, and which are quiet?
- Who is the typical visitor (age, origin, children, ride preference, ticket type)?

## Files in this folder

| File | What it is |
| --- | --- |
| `Amusement_Park_ABC_DataSET.xlsx` | The source data only. One sheet, `Amusement_Park_Data`, 70,523 records. |
| `KINGSwarrior.xlsx` | My working workbook: Dashboard, Analysis, Data, and Notes. |
| `README.md` | This explanation of how I built it. |

Inside `KINGSwarrior.xlsx` the sheets are:

| Sheet | Role |
| --- | --- |
| **Dashboard** | The page I present. Gridlines are off. Eight charts, plus one sentence at the top that is a formula. |
| **Analysis** | The calculation sheet. Summary tables use `SUMIFS`, `AVERAGEIFS`, and `AVERAGE`. The charts read these cells. |
| **Data** | A copy of the source, after cleaning, with three extra formula columns. |
| **Notes** | Definitions, the cleaning I did, and the assumptions a reader needs. |
| Sheet1, Sheet2, Sheet3 | Blank sheets left over from the workbook. They are not part of the dashboard. |

## The dataset

70,523 rows, 17 original columns, dates from **1 January 2018** to **31 December 2023**. There is an Excel table named `Table_1` covering `A1:Q70524`.

| Column | What it means | What I found in the values |
| --- | --- | --- |
| Date | Visit date | 1 Jan 2018 – 31 Dec 2023 |
| Visitor_ID | ID of the visit record | Unique. No duplicates. |
| Geographic_Origin | Where the visitor comes from | Local, Domestic, International |
| Age | Age of the visitor | 19 to 35 |
| Gender | Gender | Male, Female, Other, plus a few lowercase `male` / `female` |
| Location | Which park | Nepal, China, Singapore |
| Ticket Type | Ticket bought | Regular, Fast Track |
| Ticket Price per Visitor | Price charged for one person | 1,000 to 3,200 |
| No of Visitors | People in that party | 1 to 12 |
| Type_of_Ride_Preferred | Ride the group preferred | Roller Coasters, Drop Towers, Swing Rides, Ferris Wheels, Water Slides, Bumper Cars |
| Accompanied_by_Children | Children in the party | Yes, No |
| Number_of_Rides_Played | Rides taken on that visit | 3 to 12 |
| Check_In_Time | Arrival time | 10:00–13:59 (stored as an Excel time) |
| Check_Out_Time | Leaving time | 14:00–19:59 |
| Visitor_Satisfaction | Satisfaction score | 2.1 to 5.0 |
| Ride_Quality_Rating | Ride quality score | 2.0 to 5.0 |
| Cleanliness_Rating | Cleanliness score | 2.1 to 5.0 |

Two things I had to decide before any chart:

**Footfall is the sum of `No of Visitors`.** One row is one party, and a party can be up to 12 people. Counting rows would understate the crowd. Across all parks the row count is 70,523, while footfall is **406,982**.

**Revenue is ticket price times party size.** The file does not name a currency, so I kept the source units and said so on the Notes sheet. Comparing Nepal, China, and Singapore only makes sense if those units are the same currency.

## How I built it, step by step

### 1. Inspect the raw file

I opened `Amusement_Park_ABC_DataSET.xlsx` and looked at the header row before changing anything.

- I turned on **Filter** (Data → Filter) and clicked each category column to see the unique labels.
- I checked the bottom of the sheet: the last used row is 70,524, which is the header plus 70,523 records.
- I looked past column Q. Three extra columns were empty. Those are the “Unnamed” columns I removed later.
- Gender was the only messy field: most cells were `Male` / `Female` / `Other`, and some were `male` / `female`.

### 2. Copy the data into my own workbook

I created a new workbook and saved it as `KINGSwarrior.xlsx`.

1. On the source sheet I selected `A1:Q70524` (the real columns only).
2. I copied that block and pasted it into a sheet I renamed **Data**.
3. I renamed the other sheets I needed to **Dashboard**, **Analysis**, and **Notes**.

Pasting values (Home → Paste → Values) keeps the original file as the backup. Dates stay as Excel date numbers, and times stay as fractions of a day, which is what `YEAR` and `MONTH` need.

### 3. Clean the gender labels

`SUMIFS` treats `male` and `Male` as different labels, so a gender chart would have split the same group in two. I fixed that with `PROPER`, which capitalises the first letter and leaves `Male`, `Female`, and `Other` alone.

1. In a spare column, on row 2, I entered `=PROPER(E2)`.
2. I filled that formula down to row 70,524.
3. I copied the helper column and used **Paste Values** over column E.
4. I deleted the helper column.

After that, column E contains only `Male`, `Female`, and `Other`.

I also checked for blanks and duplicate `Visitor_ID`s. There were no blank cells in the 17 columns, no duplicate rows, and no duplicate visitor IDs, so I did not delete any records.

### 4. Add the columns the charts need

The source has a date and a price, but it does not have revenue, year, or month. I added those on the Data sheet so the Analysis sheet can sum by park and by year without repeating a long formula.

Headers in row 1:

| Cell | Header |
| --- | --- |
| R1 | Revenue |
| S1 | Year |
| T1 | Month |

Formulas in row 2, then filled down to row 70,524:

```excel
R2: =H2*I2
S2: =YEAR(A2)
T2: =MONTH(A2)
```

`H` is Ticket Price per Visitor and `I` is No of Visitors, so revenue on a row is price times party size. `YEAR` and `MONTH` read the date in column A. I spot-checked row 2: price 3,200 times 6 visitors is revenue 19,200, and the date falls in November 2022, which matches `YEAR` = 2022 and `MONTH` = 11.

I then turned on Filter for `A1:T70524` so I could scan a year or a park while I was building the tables.

### 5. Build the Analysis sheet with formulas

The Dashboard does not calculate. It only draws charts from the Analysis sheet. I typed the category labels myself (park names, years, months, age bands) and let formulas fill the numbers.

Every range is locked with `$` so I could fill the formula across without it sliding off the data. The criteria cell (the park name or the year) stays relative so each row looks up its own label.

**1. Park performance** — row 4 is the header, rows 5–7 are Nepal, China, and Singapore, row 8 is the total.

```excel
B5: =SUMIFS(Data!$I$2:$I$70524,Data!$F$2:$F$70524,$A5)
C5: =SUMIFS(Data!$R$2:$R$70524,Data!$F$2:$F$70524,$A5)
D5: =AVERAGEIFS(Data!$H$2:$H$70524,Data!$F$2:$F$70524,$A5)
E5: =IF(B5=0,0,C5/B5)
F5: =AVERAGEIFS(Data!$O$2:$O$70524,Data!$F$2:$F$70524,$A5)
G5: =AVERAGEIFS(Data!$P$2:$P$70524,Data!$F$2:$F$70524,$A5)
H5: =AVERAGEIFS(Data!$Q$2:$Q$70524,Data!$F$2:$F$70524,$A5)
I5: =C5/$C$8
J5: =B5/$B$8
```

I filled B5:J5 down through row 7, then put totals on row 8:

```excel
B8: =SUM(B5:B7)
C8: =SUM(C5:C7)
D8: =AVERAGE(Data!$H$2:$H$70524)
E8: =IF(B8=0,0,C8/B8)
F8: =AVERAGE(Data!$O$2:$O$70524)
G8: =AVERAGE(Data!$P$2:$P$70524)
H8: =AVERAGE(Data!$Q$2:$Q$70524)
```

`SUMIFS` on column I is footfall. `SUMIFS` on column R is revenue. Column D is the average ticket printed on the record. Column E is revenue divided by footfall, which weights the price by party size, so it sits a little below the simple average. Columns I and J are each park’s share of the total. I formatted I and J as percentages.

**2. Footfall by year and park** — years 2018–2023 down column A, park names in B11:D11.

```excel
B12: =SUMIFS(Data!$I$2:$I$70524,Data!$S$2:$S$70524,$A12,Data!$F$2:$F$70524,B$11)
E12: =SUM(B12:D12)
F13: =E13/E12-1
```

The year criterion is `$A12` (this row’s year) and the park criterion is `B$11` (this column’s park). I filled that across the three parks and down the six years. Column F is year-on-year growth, starting in 2019, formatted as a percentage.

**3. Revenue by year and park** — same layout, summing column R instead of column I.

```excel
B21: =SUMIFS(Data!$R$2:$R$70524,Data!$S$2:$S$70524,$A21,Data!$F$2:$F$70524,B$20)
```

**4. Average ticket price by year**

```excel
B30: =AVERAGEIFS(Data!$H$2:$H$70524,Data!$S$2:$S$70524,$A30,Data!$F$2:$F$70524,B$29)
E30: =AVERAGEIFS(Data!$H$2:$H$70524,Data!$S$2:$S$70524,$A30)
```

**5. Monthly seasonality** — month names in A39:A50 and month numbers 1–12 in B39:B50.

```excel
C39: =SUMIFS(Data!$I$2:$I$70524,Data!$T$2:$T$70524,$B39)
D39: =SUMIFS(Data!$R$2:$R$70524,Data!$T$2:$T$70524,$B39)
E39: =C39/AVERAGE($C$39:$C$50)
```

The index is that month’s footfall divided by the average month. **1.00 means an average month.** I pooled all six years. Each year has a full set of days, so January can be compared with February directly.

**6. Age bands** — I split the ages I actually have (19–35) into 19–22, 23–26, 27–30, and 31–35.

```excel
D54: =SUMIFS(Data!$I$2:$I$70524,Data!$D$2:$D$70524,">="&B54,Data!$D$2:$D$70524,"<="&C54)
E54: =D54/SUM($D$54:$D$57)
```

**7. Visitor origin, ride type, ticket type, gender, and children** — each one is a `SUMIFS` on footfall (column I) against the label in column A. Ticket type also has average price and revenue:

```excel
B61: =SUMIFS(Data!$I$2:$I$70524,Data!$C$2:$C$70524,$A61)
C61: =B61/SUM($B$61:$B$63)
```

The same pattern is used for ride type (column J), ticket type (column G), gender (column E), and accompanied by children (column K).

**8. Averages for the headline sentence**

```excel
B92: =AVERAGE(Data!$D$2:$D$70524)
B93: =AVERAGE(Data!$I$2:$I$70524)
B94: =AVERAGE(Data!$L$2:$L$70524)
```

Those are average age, average party size, and average rides played.

### 6. Insert the charts from the Analysis ranges

I selected the labels and the values, inserted the chart, and moved it onto the Dashboard sheet (right-click the chart → Move Chart → Object in → Dashboard). I left the Total columns out of the charts so a total is not drawn as an extra park.

| Chart on the Dashboard | Excel chart | Cells I selected |
| --- | --- | --- |
| Revenue by park | Clustered column | `Analysis!A4:A7` and `C4:C7` |
| Footfall by year and park | Clustered column | `Analysis!A11:D17` |
| Revenue by year (stacked by park) | Stacked column | `Analysis!A20:D26` |
| Average ticket price by year | Line | `Analysis!A29:D35` |
| Monthly seasonality index | Line | `Analysis!A38:A50` and `E38:E50` |
| Visitors by age band | Clustered column | `Analysis!A53:A57` and `D53:D57` |
| Visitor origin | Doughnut | `Analysis!A60:B63` |
| Preferred ride type | Bar | `Analysis!A66:B72` |

For a chart that skips a column (revenue by park uses column C, not the footfall in column B), I held Ctrl and selected the two ranges together before Insert → Chart.

I arranged them in two columns and four rows on the Dashboard, with a narrow column A as a margin. Then I turned gridlines off for that sheet only (View → Show → Gridlines).

### 7. Add the one-line summary

The only written sentence on the Dashboard is a formula, so it stays in step with the Analysis sheet. I merged `B1:P1` and entered:

```excel
="Typical visitor: age "&TEXT(Analysis!B92,"0")&", "&TEXT(Analysis!C61,"0%")&" local, "&TEXT(Analysis!C87,"0%")&" visit with children. Profile is near-identical across all three parks."
```

It currently reads: typical visitor age 26, 68% local, 50% visit with children.

### 8. Write down the rules on the Notes sheet

I put the definitions next to the charts so I would not have to remember them later:

- Footfall = sum of `No of Visitors`.
- Revenue = ticket price × number of visitors.
- Seasonality index = month footfall ÷ average monthly footfall.
- Currency is not stated in the source.
- Gender labels were standardised, and the three empty columns were removed.
- Average ticket prices jumped in 2022, so the revenue growth in 2022 and 2023 is price as well as volume.
- Footfall rose in 2020 and 2021. That is unusual for amusement parks, and I kept the source as it is.
- Age, origin, children, and ride choice look almost the same in all three parks.

### 9. Check that the tables agree

Before I treated the dashboard as finished I checked:

- Nepal + China + Singapore footfall equals the total, 406,982, and the three revenue shares add to 100%.
- The four age-band shares add to 100%, and so do origin, gender, ride type, and children.
- A single data row’s revenue equals its price times its party size.
- The 2018–2023 yearly totals add back to the park totals.

## What the dashboard shows

These figures are the calculated values on the Analysis sheet.

**The three parks have almost the same crowd, and different prices.**

| Park | Footfall | Share of footfall | Revenue | Share of revenue | Average ticket |
| --- | ---: | ---: | ---: | ---: | ---: |
| Nepal | 136,107 | 33.4% | 214,144,700 | 28.1% | 1,576 |
| China | 134,459 | 33.0% | 288,165,700 | 37.8% | 2,149 |
| Singapore | 136,416 | 33.5% | 260,932,200 | 34.2% | 1,915 |
| **Total** | **406,982** | **100%** | **763,242,600** | **100%** | **1,880** |

China is the smallest park by footfall and the largest by revenue, because its ticket is the expensive one. Nepal is the opposite: a full share of visitors and the lowest share of revenue.

**Volume grew, then price jumped.** Footfall dipped in 2019 (about −14%), then rose in 2020 (about +36%) and 2021 (about +49%). 2022 footfall only rose about 7%, but revenue rose about 65%, because the average ticket went up by roughly half (about 49% in China and about 61% in Singapore). 2023 grew again by about 20% in both footfall and revenue, with prices staying at the new level. Satisfaction, ride quality, and cleanliness barely differ by park (about 3.86, 3.50, and 3.86).

**The year is fairly flat.** July is the busiest month (seasonality index about 1.05) and February is the quietest (about 0.93). No month is a real peak or a real off-season.

**The visitor looks the same everywhere.**

- Average age is about 26. The 23–26 band is the largest slice of footfall (about 28%), and the other three bands are close behind.
- About 68% of footfall is local, 24% domestic, and 8% international.
- About half of footfall comes with children (49.6% yes, 50.4% no).
- Gender is about 52% male, 44% female, and 4% other.
- Ride preferences are close together. Roller coasters lead at about 18.6% of footfall, and water slides are last at about 16.0%.
- Regular and Fast Track carry almost the same footfall (about 203,800 and 203,200). Fast Track’s average price is about 2,280 against about 1,481 for Regular, so Fast Track produces most of the revenue (about 462 million against about 301 million).
- A typical record is a party of about 5.8 people who take about 7.2 rides.

Because the mix of age, origin, children, and rides is almost the same in Nepal, China, and Singapore, the useful difference between the parks is price and revenue, which is what the first four charts are there to show.

## How to open it

1. Open `KINGSwarrior.xlsx` in Excel.
2. If Excel asks, enable calculation and let the sheet finish (the Data sheet is 70,000 rows of formulas).
3. Start on **Dashboard**. Use **Analysis** if you need the table behind a chart, and **Notes** for the definitions.
4. To refresh after a data change, press F9, or Formulas → Calculate Now.

The charts are linked to the Analysis cells, and those cells are linked to Data. I did not paste the chart numbers in by hand.

## Assumptions I am explicit about

- The source never names a currency. Cross-park revenue compares the numbers as stored.
- Footfall counts people in the party, using `No of Visitors`.
- Ratings are used as given. I did not rescale them.
- The 2020 and 2021 footfall increase is left as the file records it.
- Check-in and check-out times are in the data and are not on the dashboard. I focused on attendance, revenue, price, season, and who the visitor is.
