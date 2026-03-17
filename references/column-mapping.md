# Column Mapping Reference

Common rent roll column name variations mapped to canonical field names.
Use this as a fuzzy-match dictionary when encountering unfamiliar column headers.
Match case-insensitively. Prefer exact matches, then substring matches, then ask the user.

MRI Software exports are prioritized since they're the most common source format,
but every major PMS is covered.

---

## Unit Number
**MRI:** Unit, Unit Code, Unit ID, Unit Ref
**Yardi:** Unit, Unit Code, UnitID
**RealPage:** Unit #, Unit Number, Unit No
**Entrata:** Unit Number, Unit
**AppFolio:** Unit
**Generic/Broker:** Unit, Unit #, Unit No, Unit No., Apt, Apt #, Apt No, Apartment, Suite, Suite #, Space, Space #, Bldg-Unit

## Floor Plan
**MRI:** Unit Type, Floor Plan, Plan Code, Unit Type Code, Type
**Yardi:** FloorPlan, Floor Plan, UnitType, FP Code
**RealPage:** Floorplan, Floor Plan, Unit Type, FP
**Entrata:** Floor Plan, Floorplan Name, Unit Type
**AppFolio:** Unit Type
**Generic/Broker:** Floor Plan, Floorplan, Unit Type, Type, Plan, Model, Bed/Bath, BR/BA, Bedroom/Bathroom, Configuration, Layout, Style, Plan Name, FP, Unit Model, Design

**If not found:** Look for separate Beds/Bedrooms and Baths/Bathrooms columns.
Construct as `{beds}BR/{baths}BA`.

## Square Footage
**MRI:** Sq Ft, SqFt, Unit Sq Ft, Rentable Sq Ft, SQFT
**Yardi:** SQFT, SqFt, Square Feet, Sq Ft
**RealPage:** Sq Ft, SF, Square Footage
**Entrata:** Square Feet, Sq Ft
**AppFolio:** Square Feet
**Generic/Broker:** SF, Sq Ft, SqFt, Sqft, Square Feet, Square Footage, RSF, Rentable SF, Rentable Sq Ft, Net SF, NRSF, Unit Size, Size, Area, Sq. Ft., Sq.Ft.

## Market Rent
**MRI:** Market Rent, Mkt Rent, Market Rate, Asking Rent, Scheduled Market Rent
**Yardi:** Market Rent, Mkt Rent, Asking Rent, Market Rate
**RealPage:** Market Rent, Street Rent, Asking Rent
**Entrata:** Market Rent, Asking Rent
**AppFolio:** Market Rent
**Generic/Broker:** Market Rent, Market, Mkt Rent, Mkt, Asking Rent, Asking, Pro Forma Rent, Pro Forma, Proforma, PF Rent, Scheduled Rent, Street Rent, New Lease Rent, Target Rent, Quoted Rent, Market Rate, Current Market, Mkt Rate, Market Monthly

**Disambiguation:** "Scheduled Rent" sometimes means in-place rent depending on the PMS.
If both "Scheduled Rent" and "Actual Rent" appear, Scheduled = Market, Actual = In-Place.
In MRI specifically, "Scheduled Rent" typically refers to the contracted/in-place rent, not market.

## In-Place Rent
**MRI:** Actual Rent, Current Rent, Charge Amount, Monthly Rent, Rent Amount, Contract Rent, Scheduled Rent (see disambiguation above)
**Yardi:** Actual Rent, Current Rent, Monthly Rent, Charge, Lease Rent
**RealPage:** Actual Rent, Current Rent, Resident Rent, Effective Rent
**Entrata:** Current Charge, Actual Rent, Lease Rent
**AppFolio:** Rent
**Generic/Broker:** In-Place Rent, In Place Rent, InPlace Rent, Actual Rent, Current Rent, Contract Rent, Lease Rent, Monthly Rent, Rent, Charged Rent, Billing Rent, Base Rent, Resident Rent, Gross Rent, Total Rent, Effective Rent, Tenant Rent

**Disambiguation:** If both "Rent" and "Market Rent" exist, "Rent" = In-Place.
If only "Rent" exists with no market rent column, ask the user whether it represents market or in-place.

## Lease Start
**MRI:** Lease From, Lease Start, Move In Date, Lease Begin, Start Date
**Yardi:** Lease Start, Lease From, MoveIn
**RealPage:** Lease Start, Move In, Start Date
**Entrata:** Lease Start Date, Move In Date
**AppFolio:** Lease Start
**Generic/Broker:** Lease Start, Start Date, Lease Begin, Move In, Move-In Date, Commencement, Lease Commencement, Lease Start Date, Begin Date, Lease From, Start

## Lease End
**MRI:** Lease To, Lease End, Lease Expiration, Expire Date, Lease Thru
**Yardi:** Lease End, Lease Expiration, Lease To, Expire
**RealPage:** Lease End, Expiration, Expire Date
**Entrata:** Lease End Date, Lease Expiration
**AppFolio:** Lease End
**Generic/Broker:** Lease End, End Date, Lease Expiration, Expiration, Expire Date, Lease Expire, Lease End Date, Lease Expiry, Expiry Date, Lease Through, Lease To, Maturity Date, End

## Tenant Name
**MRI:** Tenant, Tenant Name, Resident Name, Name
**Yardi:** Tenant, Resident, Name
**RealPage:** Resident Name, Tenant Name, Name
**Entrata:** Resident, Tenant Name
**AppFolio:** Tenant
**Generic/Broker:** Tenant, Tenant Name, Resident, Resident Name, Lessee, Name, Occupant, Renter, Tenant/Resident

## Status
**MRI:** Status, Unit Status, Occupancy Status, Occ Status, Vacancy Status
**Yardi:** Status, Unit Status, Occupancy
**RealPage:** Status, Occ Status, Availability
**Entrata:** Status, Unit Status
**AppFolio:** Status
**Generic/Broker:** Status, Occupancy, Occ Status, Occupancy Status, Lease Status, Unit Status, Availability, Occ/Vac, Occupied/Vacant, Current Status, Disposition

**Status value mapping:**
```
occupied:    "Occupied", "Current", "Leased", "Renewed", "Renewal", "Rented", "Active"
vacant:      "Vacant", "Available", "Vacant-Ready", "Vacant-Unready", "Vacant Ready",
             "Vacant Not Ready", "VR", "VNR", "Notice", "Notice to Vacate", "NTV"
model:       "Model", "Show Unit", "Show"
down:        "Down", "Down Unit", "Maintenance", "Rehab", "Make Ready", "Offline",
             "Out of Service", "Renovation"
employee:    "Employee", "Staff", "Comp", "Non-Revenue", "NR", "House"
pre-leased:  "Pre-Leased", "Approved", "App Approved", "Future Resident",
             "Approved App", "Pending Move-In"
```

**If status column is missing:** Infer from Tenant Name column.
Non-empty tenant name = occupied, "Vacant" or empty = vacant.
Flag this inference in assumptions.

## Concessions
**MRI:** Concession, Concession Amount, Monthly Concession, Conc Amt
**Yardi:** Concession, Concessions, Concession Amt
**RealPage:** Concession, Monthly Concession
**Entrata:** Concession, Concession Amount
**Generic/Broker:** Concession, Concessions, Monthly Concession, Concession Amount, Discount, Adjustment, Credit, Allowance, Conc, Conc Amt

**Treatment:** If the value looks like a one-time amount (significantly higher than monthly rent),
it may be a total concession package. Divide by lease term months to get monthly. Note in assumptions.

## Lease Type
**MRI:** Lease Type, Program, Restriction Level, AMI, Subsidy Type
**Yardi:** Lease Type, Program, Affordable, Tax Credit
**RealPage:** Unit Category, Revenue Type, Program
**Generic/Broker:** Lease Type, Program, Restriction, Income Restriction, Affordability, LIHTC, Tax Credit, Subsidy, AMI Level, Unit Category, Revenue Type, Rate Type

## Move-In Date
**MRI:** Move In, Move In Date, Actual Move In
**Yardi:** MoveIn, Move In Date
**Generic/Broker:** Move In, Move-In, Move In Date, Actual Move In, MI Date

## Renewal
**MRI:** New/Renewal, Lease Type (when values are "New"/"Renewal"), Transaction
**Yardi:** New/Renew, Lease Transaction
**Generic/Broker:** Renewal, Renewal/New, Lease Type (when values are "New"/"Renewal"), New/Renewal, R/N, Transaction Type

## Beds / Baths (used to construct floor plan if no floor plan column)
**Beds:** Beds, Bedrooms, BR, Bed, # Beds, Num Beds, Bedroom Count, # Bedrooms
**Baths:** Baths, Bathrooms, BA, Bath, # Baths, Num Baths, Bathroom Count, # Bathrooms

## Columns to Ignore
These commonly appear but are not needed for the unit mix:
- Balance, Deposit, Security Deposit, Pet Rent, Pet Deposit, Pet Fee
- Parking, Storage, Garage, Carport
- RUBS, Water/Sewer, Trash, Insurance, Utility Allowance, Cable
- Other Income, Misc Charges, Late Fees, NSF Fees
- Building, Floor, Phase, Property
- Notes, Comments, Memo
- Move Out Date, Move Out Reason, Prior Tenant
- Application Date, Application Fee
