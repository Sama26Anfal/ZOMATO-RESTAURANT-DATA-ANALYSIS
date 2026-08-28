# Zomato Restaurant Analysis — Data-Driven Expansion Strategies

**Author:** Syeda Sama Anfal

## Project Overview

This project analyzes restaurant-level data to identify potential expansion markets for Zomato and translate the analysis into practical restaurant strategy recommendations.

The work combines Excel-based data cleaning, lookup functions, conditional formulas, PivotTables, comparative analysis, charts, and a management-oriented dashboard.

## Business Problem

The analysis focuses on identifying markets where new restaurant ventures may have attractive potential by considering:

- Existing restaurant presence as an indicator of platform saturation
- Customer ratings and voting/engagement
- City-level opportunities within selected countries
- Cuisine performance
- Pricing and expenditure patterns
- Online delivery and table-booking availability
- Restaurant opening trends over time

> **Important:** Restaurant count in this dataset is a measure of Zomato-listed restaurants in the supplied data. It should not be interpreted as the complete restaurant market size or total competitor count in a country.

## Dataset Snapshot

| Metric | Value |
|---|---:|
| Restaurants analyzed | 9,551 |
| Cities | 141 |
| Countries | 15 |
| Cuisine types | 146 |
| Overall average rating | 2.89 |
| Dataset tables | 2 |
| Raw-data attributes | 20 |
| Country-description attributes | 2 |

## Key Findings

### Expansion Markets

The analysis identified five priority countries based on relatively low Zomato-listed restaurant counts combined with strong customer ratings and/or engagement:

1. **Philippines** — 22 restaurants; average rating 4.47
2. **Indonesia** — 21 restaurants; average rating 4.30
3. **Turkey** — 34 restaurants; average rating 4.30
4. **New Zealand** — 40 restaurants; average rating 4.26
5. **United Arab Emirates** — 60 restaurants; average rating 4.23

These results suggest attractive opportunities within the dataset, subject to further city-level, commercial, regulatory, and market validation.

### Priority Cities

The analysis recommends the following cities for deeper market research:

- **Philippines:** Pasig City, Quezon City
- **Indonesia:** Jakarta, Tangerang
- **Turkey:** Istanbul
- **New Zealand:** Auckland
- **United Arab Emirates:** Dubai, Abu Dhabi

### Service Opportunity

The analysis found higher average ratings among restaurants offering online delivery and among restaurants offering table booking.

A specific gap identified in the workbook is **1,694 restaurants** that:
- do not offer online delivery,
- are in the lowest price range, and
- have an average cost for two of **≤ ₹250** after currency conversion.

This represents a useful service-gap segment for further investigation.

### Cuisine Strategy

The project analysis shows an upward pattern in average ratings as the number of cuisines offered increases, with the strongest observed range around **4–6 cuisines**. The recommendation is to diversify carefully while maintaining consistent quality and adapting the menu to local preferences.

### Pricing

The analysis indicates a positive relationship between average expenditure and restaurant ratings in the supplied dataset. The project therefore recommends market-aligned pricing rather than a one-size-fits-all price strategy.

## Methodology

1. **Data preparation**
   - Reviewed the raw restaurant and country-description tables.
   - Filled missing cuisine values with `Unknown`.
   - Standardized known city/currency inconsistencies.
   - Added country names using `VLOOKUP`.
   - Created helper fields for year, currency symbol, customized price, INR-converted cost, and eligible ratings.

2. **Descriptive analysis**
   - Used PivotTables to summarize restaurant counts, ratings, votes, cuisines, countries, and opening years.
   - Compared country and city performance.

3. **Conditional analysis**
   - Used `COUNTIFS`, `IF`, `AND`, `AVERAGE`, string functions, and an array formula for the required business questions.

4. **Visualization**
   - Built charts for country distribution, opening trends, pricing, ratings, votes, cuisines, and service availability.
   - Included an interactive Excel dashboard for management-oriented review.

## Files

```text
.
├── README.md
├── Zomato_Restaurant_Analysis_Sameeuddin_Rashad.pptx
├── Zomato_Project_Analysis_Workbook.xlsx
└── Zomato_Project_Objective_and_Subjective_Analysis.docx
```

### Presentation
The PowerPoint presents the business problem, methodology, findings, expansion markets, city recommendations, service strategy, pricing insights, dashboard interpretation, conclusion, and acknowledgement.

### Excel Workbook
The workbook contains the restaurant data, working calculations, charts, dashboard, and country-description/reference data. The cleaned version also standardizes the documented currency encoding issue.

### Analysis Documentation
The DOCX contains the detailed objective and subjective questions, formulas, analytical approaches, findings, and recommendations.

## How to Review the Project

1. Start with the **PowerPoint** for the executive story.
2. Open the **Excel workbook** to inspect calculations, charts, and dashboard outputs.
3. Use the **DOCX** to review the detailed question-by-question methodology and formulas.

## Example Excel Techniques

```excel
=VLOOKUP(C2,'country description'!$A$1:$B$16,2,0)

=COUNTIFS('Raw Data'!D:D,"India",'Raw Data'!Q:Q,4)

=IF(AND(Q2<4,N2="Yes"),T2,"")

=MID(L2,FIND("(",L2)+1,FIND(")",L2)-FIND("(",L2)-1)

=M2&T2

=SUM(IF('Raw Data'!O:O="No",IF('Raw Data'!R:R=1,IF('Raw Data'!V:V<=250,1,0))))
```

## Limitations & Next Steps

This analysis is a portfolio/business-analysis project using the supplied dataset. Before making an actual market-entry decision, the following should be validated:

- Current Zomato availability and market penetration by country
- Total addressable restaurant and food-delivery market
- Competitor platforms and market share
- Local regulations and licensing
- Rental, labor, delivery, and operating costs
- Customer demographics and purchasing power
- Current market conditions, since the supplied dataset is a historical snapshot

## Author

**Syeda Sama Anfal**

Data Analysis • Business Insights • Market Expansion Strategy
