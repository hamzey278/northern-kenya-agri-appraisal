# Research sources

Access date for every entry: **20 December 2026**.

## Verification status (read first)

This session's network sandbox **blocked direct access** to the main primary-source hosts. Fetch attempts to `treasury.go.ke` / `newsite.treasury.go.ke`, `knbs.or.ke`, `thedocs.worldbank.org` and `ida.worldbank.org` failed at DNS level. Each entry below therefore carries one of these status codes:

| Code | Meaning |
|---|---|
| **V1** | Primary document text read in full. *(No entries reached V1 in this session.)* |
| **V2** | A primary document exists at the URL and its title or metadata were confirmed through a search index. The specific figure or statement was seen only as a search-engine extract of that primary document. Treat it as **provisional** until someone reads the page. |
| **V3** | Secondary source (press, Wikipedia, aggregator) seen only as a search extract. Used for context only, never as a model input. |
| **NV** | Not verified. I believe it may be true, but no source was found or read. Must not be cited as fact. |

Rule applied throughout the deliverables: no V3 or NV item is used as a numerical model input without also being labelled **ASSUMPTION** in `assumptions.csv`.

---

## 1. Kenya public investment management (PIM) rules

| # | Claim used | Source | Status |
|---|---|---|---|
| S1 | The Public Finance Management (Public Investment Management) Regulations, 2022 are Legal Notice No. 54 of 2022 (Kenya Gazette Supplement No. 52, 1 April 2022), made under the PFM Act 2012. | National Treasury, *Published PIM Regulations*, https://newsite.treasury.go.ke/sites/default/files/PIM/Published-PIM-Regulations.pdf | V2 |
| S2 | The regulations define a project cycle running from identification and planning, through concept note, pre-feasibility and feasibility, to selection and budgeting, implementation, monitoring and evaluation, and closure. A "pipeline project" is one that has been appraised, approved and uploaded to the Public Investment Management Information System (PIMIS). | As S1; also IMF, *Kenya: Technical Assistance Report – Climate Module of the PIMA* (Feb 2024), https://www.imf.org/en/publications/technical-assistance-reports/issues/2024/02/22/kenya-technical-assistance-report-climate-module-of-the-public-investment-management-545146 | V2 |
| S3 | The PIM Unit at the National Treasury plays a gatekeeping role (reviewing and appraising proposed projects before approval). PIMIS has separate review workflows for pre-feasibility and feasibility studies. | National Treasury PIM Unit page, https://treasury.go.ke/?p=3104 ; *PIMIS User Manual* (2024), https://www.treasury.go.ke/wp-content/uploads/2024/08/PIMIS-User-Manual.pdf | V2 |
| S4 | The *Economic Project Appraisal Manual for Kenya* (May 2021) and a *National Parameters* report (29 Sept 2021: EOCK, economic opportunity cost of labour, social value of time, conversion factors) exist. **The numerical values (discount rate, shadow exchange rate, conversion factors) could not be read.** | https://newsite.treasury.go.ke/sites/default/files/PIM/Economic-Project-Appraisal-Manual.pdf ; https://treasury.go.ke/sites/default/files/PIM/Final-National-Parameters-EOCL-SVT-and-Final-ommodity-Specific-Conversion-Factors-for-Project-Evaluation-in-Kenya-2021-09-29.pdf | V2 (existence only) / NV (values) |
| S5 | Monetary thresholds that decide whether a pre-feasibility or full feasibility study is needed: **not found**. | — | NV |

## 2. National and county plans

| # | Claim used | Source | Status |
|---|---|---|---|
| S6 | The Fourth Medium Term Plan (MTP IV) 2023–2027 implements Vision 2030 and is aligned to the Bottom-Up Economic Transformation Agenda (BETA). Agriculture is the first BETA core pillar. Livestock and crop value chains, and food security, are priorities. | FAOLEX record, https://faolex.fao.org/en/documents/LEX-FAOC227313/kenya-vision-2030-fourth-medium-term-plan-2023-2027-ken-2024 ; State Dept for Economic Planning, https://planning.go.ke/?p=9034 ; Treasury MTP IV highlights, https://www.treasury.go.ke/wp-content/uploads/2023/08/KEY-HIGHLIGHTS-OF-MTP-IV-PRESENTATION-for-PS-2024-25-MTEF-Budget-Launch-REV-17-08-2023-2023hrs.pdf | V2 |
| S7 | Turkana CIDP 2023–2027 exists and has an agriculture, livestock development and fisheries section. | KIPPRA repository, https://repository.kippra.or.ke/handle/123456789/4519 | V2 (existence/structure only) |
| S8 | Marsabit CIDP 2023–2027 exists (agriculture, livestock and fisheries sector chapter). The Marsabit Climate Change Action Plan 2023–2027 lists climate-smart agriculture and flood-based irrigation. | https://repository.kippra.or.ke/handle/123456789/4513 ; https://faolex.fao.org/en/documents/LEX-FAOC231727/marsabit-county-climate-change-action-plan-2023-2027-ken-2023 | V2 |
| S9 | Isiolo CIDP III 2023–2027 exists (agriculture, livestock, fisheries and special programmes). | https://repository.kippra.or.ke/handle/123456789/4433 ; https://isiolo.go.ke/wp-content/uploads/2025/04/County-Integrated-Development-Plan-III-County-Government-of-Isiolo.pdf | V2 |
| S10 | Wajir CIDP 2023–2027 exists. The Wajir Fiscal Strategy Paper 2023 says the CIDP prioritises food security, ending drought emergencies and investment in agriculture and livestock production. | https://repository.kippra.or.ke/handle/123456789/4365 ; https://repository.kippra.or.ke/handle/123456789/5025 | V2 |
| S11 | Mandera CIDP 2023–2027 exists (third edition, Dec 2022), with an agriculture, livestock, fisheries and irrigation section. | https://www.manderaassembly.go.ke/storage/cidp/CIDP-2023-2027.pdf ; https://repository.kippra.or.ke/items/72d838ec-67ce-410b-ab66-feee7e267f6f | V2 |
| — | **Gap:** no CIDP programme budgets, targets or flagship irrigation projects were read. The alignment claims in the Appraisal Report are therefore made at sector level only. | — | NV |

## 3. World Bank structure, safeguards and IDA terms

| # | Claim used | Source | Status |
|---|---|---|---|
| S12 | The Environmental and Social Framework (ESF) was approved on 4 Aug 2016 and took effect on 1 Oct 2018. It has a Bank policy and ten Environmental and Social Standards (ESS1–ESS10). ESS1 covers assessment and management of E&S risks, ESS2 labour, ESS3 resource efficiency and pollution, ESS8 cultural heritage, ESS9 financial intermediaries, and ESS10 stakeholder engagement. | World Bank ESS brief, https://www.worldbank.org/en/projects-operations/environmental-and-social-framework/brief/environmental-and-social-standards ; ESF text, https://ppp.worldbank.org/public-private-partnership/sites/ppp.worldbank.org/files/2022-05/ESFramework.pdf | V2 |
| S13 | ESS4 (community health and safety), ESS5 (land acquisition and involuntary resettlement), ESS6 (biodiversity) and ESS7 (Indigenous Peoples / Sub-Saharan African Historically Underserved Traditional Local Communities). | Analyst knowledge of the ESF; not confirmed in an extract this session | NV (high confidence, but unverified) |
| S14 | Kenya is classified as an IDA **blend** country (eligible for both IDA and IBRD). | World Bank PSW eligibility list FY24, https://thedocs.worldbank.org/en/doc/d122ead39dd7410e846709f5c6c45a55-0410012024/original/PSW-eligible-countries-FY24-Jan-2024.pdf ; Business Daily (undated extract), https://www.businessdailyafrica.com/bd/economy/kenya-fourth-largest-borrower-of-world-bank-low-interest-loans-4485030 | V2 (FY24) / V3. **Status for FY27 not confirmed.** |
| S15 | IDA21 blend terms: 25-year maturity, 5-year grace, principal repaid at 5% a year in years 6–25 (extract from the IDA21 terms sheet effective 1 Jul 2026). Interest rate and service charge **not read**. | https://thedocs.worldbank.org/en/doc/45848f4b32bdefb1317a37feb9aba4c1-0410012026/related/IDA21-Terms-effective-07-01-2026.pdf ; https://ida.worldbank.org/en/financing/ida-lending-terms | V2 (garbled extract) |
| S16 | The standard Project Appraisal Document (PAD) section structure was not retrieved. The appraisal report follows a generic investment-appraisal structure set by the brief, not a claimed World Bank template. | — | NV |

## 4. Macro-fiscal and exchange rate

| # | Claim used | Source | Status |
|---|---|---|---|
| S17 | The October 2024 IMF–World Bank DSA rates Kenya at **high risk** of external and overall debt distress, with debt assessed as sustainable. Public debt peaked at about 72% of GDP at end-FY2022/23. | National Treasury, *Debt Sustainability Analysis October 2024*, https://www.treasury.go.ke/wp-content/uploads/2025/12/Debt-Sustainability-Analysis-October-2024.pdf ; IMF TA report (Apr 2026), https://www.imf.org/en/publications/technical-assistance-reports/issues/2026/04/09/kenya-technical-assistance-report-report-on-data-quality-assessment-for-public-sector-debt-575297 | V2 |
| S18 | KES/USD was about **130.1** on 10 Dec 2026 (CBK weekly bulletin) and about 130.4 on 17 Dec 2026 (press). The Central Bank Rate is 8.75%. | CBK Weekly Bulletin 11 Dec 2026, https://centralbank.go.ke/wp-content/uploads/documents/Weekly-CBK-Bulletin-December-11-2026.pdf ; https://thekenyatimes.com/business/kenyan-shilling-weakens-against-us-dollar-as-cbk-reveals-latest-exchange-rate/ | V2 / V3 |

## 5. Existing projects in the five counties (duplication screen)

| # | Project | What was found | Status |
|---|---|---|---|
| S19 | **DRIVE** (De-risking, Inclusion and Value Enhancement of Pastoral Economies; regional, World Bank) | Approved June 2022 (USD 327.5 m regional). Kenya coverage reported as 21 ASAL counties, including Turkana, Marsabit, Mandera, Wajir and Isiolo. Covers livestock insurance, finance and market access for pastoralists. **High overlap risk** with any livestock component. | https://www.worldbank.org/en/news/press-release/2022/06/23/world-bank-boosts-pastoral-economies-and-climate-action-in-the-horn-of-africa ; https://kilimo.go.ke/?p=4475 : V2 / V3 |
| S20 | **Hunger Safety Net Programme (HSNP)** | Cash transfers since 2009 in Turkana, Marsabit, Mandera and Wajir. Possible complementarity (targeting registry) rather than duplication. | https://www.dai.com/our-work/projects/kenya-hunger-safety-net-programme-phase-2-hsnp2 : V3 |
| S21 | **FLLoCA** (Financing Locally-Led Climate Action, P173065, Program-for-Results) | County climate resilience investments, which may include water and rangeland works. County list not read. | https://www.treasury.go.ke/wp-content/uploads/2021/09/Technical-Assessment-TA-P173065-FLLoCA.pdf : V2 (existence) |
| S22 | **NAVCDP** (National Agricultural Value Chain Development Project) | One tracker lists a Kenya NAVCDP operation (WB-P514092), proposed with total cost USD 275 m and IDA USD 100 m, board date 28 Sep 2026. **County list and status not confirmed. The brief's "P176840" ID was not confirmed.** | https://ewsdata.rightsindevelopment.org/projects/WB-P514092/ : V3 |
| S23 | **KCSAP** (Kenya Climate Smart Agriculture Project, P154784) | The 2017 PAD exists. County coverage in the five target counties was not confirmed. | V3 / NV |
| S24 | **NEDI** (North and North Eastern Development Initiative) | World Bank umbrella for ten northern counties, including Mandera, Marsabit, Turkana and Wajir. | https://www.worldbank.org/en/news/feature/2018/05/08/boosting-prosperity-improving-equity-in-north-and-north-eastern-kenya : V2 |
| S25 | **AfDB SIVAP** (Small Scale Irrigation and Value Addition Project, 2015) | Kenyan ASAL small-scale irrigation precedent. Base-case FIRR 24% and financial NPV USD 50.6 m at 12%. EIRR not read. | https://www.gafspfund.org/sites/default/files/inline-files/Kenya_SIVAP_PAR.pdf : V2 |

## 6. Socio-economic and agronomic data

| # | Claim | Source | Status / use |
|---|---|---|---|
| S26 | KNBS *Kenya Poverty Report 2021* (KCHS 2021) is the authoritative county poverty source. Extracts **conflict**: Turkana 77.7% vs 82.7%, Mandera 71.9% vs 72.9%. Wajir, Marsabit and Isiolo figures were seen only on Wikipedia (Marsabit 66.1, Wajir 64.7, Isiolo 55.6; year unclear). | https://new.knbs.or.ke/wp-content/uploads/2023/09/The-Kenya-Poverty-Report-2021.pdf (blocked); https://en.wikipedia.org/wiki/List_of_counties_of_Kenya_by_poverty_rate | V2 (Turkana/Mandera, conflicting) / V3 (others). **Used only as an indicative range, labelled unverified.** |
| S27 | County livestock numbers (2019 Census Vol. IV) exist on census.ke. **Values not read.** | https://census.ke/dataset/cc59025c-fc70-4fc8-b2b6-3ca7bd486dae | NV (values) |
| S28 | Rainfall: Turkana is "one of the driest regions" (UNCCD). Mandera monthly normals mostly under 40 mm. **No verified annual totals.** | https://www.unccd.int/index%2ephp/news-stories/special-feature/greening-against-drought-turkana | V3 |
| S29 | Rain-fed maize/sorghum in Turkana: survey average about 12 × 90 kg bags per acre (about 2.7 t/ha, analyst conversion). Katilu irrigation pilot: maize 18–35 bags/acre (about 4–8 t/ha). National 2010–11 averages: maize 1.9 t/ha, sorghum 0.7 t/ha. | Kenyatta Univ. repository, https://ir-library.ku.ac.ke/items/537b9f0d-5a7f-4532-87bb-c9b0ff233a18 ; The Star (28 Apr 2026), https://www.the-star.co.ke/counties/north-eastern/2026-04-28-drought-pushes-pastoralists-into-irrigation-farming ; Global Yield Gap Atlas, https://yieldgap.containers.wur.nl/kenya | V3 / V2. Used to justify the *range* of the irrigated-margin assumption. |
| S30 | Africa Infrastructure Country Diagnostic (World Bank, 2008): about USD 1,000/ha investment for small-scale irrigation and about USD 1,900/ha for rehabilitation (2008 prices), with about USD 4/ha/yr O&M. | https://www.eu-africa-infrastructure-tf.net/attachments/library/aicd-background-paper-9-irrig-invest-summary-en.pdf | V2. Used as the lower bound for the irrigation cost test. |
| S31 | Small-scheme O&M cost recovery is weak in East Africa. Full cost recovery would need fees of about USD 41–102/ha/yr in some Tanzanian schemes. | AllAfrica (1 Dec 2026), https://allafrica.com/stories/202612010096.html | V3 |
| S32 | 180,000 people were in IPC Phase 4 (Emergency) across Baringo, Mandera, Marsabit and Turkana (WFP update, date per document). | https://docs.wfp.org/api/documents/WFP-0000173569/download/ | V3 |

## What would raise confidence (action list)

1. Open S4 and replace ASSUMPTION A-ECON-01 (10% discount rate) with the official Kenyan EOCK/SDR value, and A-ECON-02 (conversion factor 0.90) with the published SCF.
2. Read the KNBS 2021 county poverty table (S26) and the 2019 census livestock table (S27). Populate baselines.
3. Read each CIDP's agriculture/livestock programme matrix to check alignment and avoid financing CIDP-funded schemes twice.
4. Confirm the county lists of NAVCDP, FLLoCA, KCSAP and DRIVE with the State Department for Agriculture and the State Department for Livestock Development.
5. Confirm Kenya's FY2027 IDA classification and the applicable credit terms.
