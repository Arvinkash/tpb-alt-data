# Saturation model (outlet level) - method note
Data: Nov 6 2026 outlet universe (447,234 outlets; 236,412 core = convenience/gas + tobacco/vape), FRE/ALP flags updated
to the Nov 28 locator (1,683 FRE and 1,269 ALP stores added since Nov 6; those
not matching an outlet are added as new core outlets). Ceiling: logistic model of whether a core outlet carries the brand,
fit on mature states (TN, KY, AR, MT, NE) with outlet channel, chain size, county density / outlets per capita /
population / chain share / tobacco-vape share, and distance to the nearest brand store (set to the mature-state median when
predicting, i.e. "if covered like a mature state"). County ceiling = sum of outlet probabilities (expected carriers at maturity), floored at the county's current stores. Flavor-ban states
(CA, MA) are scaled by the observed ban/non-ban ratio. Non-core channels are held at today's stores.
The model's FY30E store rows are on a Nielsen basis; locator/Nielsen was 1.19x for ALP in Q2'26 and ~2x for FRE in Nov,
so ceilings are also shown divided by 1.2 and 2.0. Backtest: a propensity model fit on Nov 6 flags only (adds outlet-level
FRE presence/in-stock, the chain's ALP rate elsewhere and county ALP penetration, both leave-one-out) scores every
un-carried Nov 6 core outlet; we report the share of actual ALP adds since Nov 6 in the top 10% / 25% of scores. No
parameters were chosen by looking at the test. Caveats: 3 weeks of adds; locator listings are not sales; ~29% of TPB
stores were missing from Overture and were imputed (channel/geo); chain names come from Overture and are not cleaned.
