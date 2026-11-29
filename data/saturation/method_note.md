# Store saturation model - method note
County-level model of how far FRE and ALP store counts can grow. Penetration is a brand's core-channel stores divided by
core outlets (convenience/gas + tobacco/vape, Overture universe, Nov 6 2026). We fit logit penetration by weighted least
squares on counties with at least 20 core outlets in the most-penetrated states (TN, KY, AR, MT, NE), using outlet
density per square mile, outlets per capita and log population, then predict a ceiling for every county (never below its
current level). Flavor-ban states (CA, MA) get the brand's observed ban/non-ban penetration ratio
(FRE 0.81, ALP 0.48). Whitespace is ceiling x outlets minus current stores.
Non-core listings (drug, grocery, liquor; mostly Walgreens for FRE) are held at Nov 6 levels. Outlet-level chain flags were
not in the shared data, so chain share is not a feature. Backtest: fit on Nov 6 only, ranked 3,132 counties by
predicted ALP whitespace, and checked where the 1,467 ALP stores added since Nov 6 landed (1 could not be
placed in a county). Caveats: the ceiling assumes other states can reach mature-state penetration at equal density;
the Overture universe misses ~29% of TPB stores, which were added back as outlets; three weeks of adds is a short test.
