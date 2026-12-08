"""
SpendSmart Universal Synthetic Transaction Dataset Generator
============================================================
Version : 1.0
Seed    : 42
Target  : ~50,000 canonical transactions + all supporting files

Usage
-----
    python generate_dataset.py [--rows 50000] [--seed 42] [--out ./output]

Deliverables produced
---------------------
  canonical_transactions.csv
  training_annotations.csv
  train.csv / validation.csv / test.csv / challenge_test.csv
  refund_relationships.csv
  duplicate_relationships.csv
  customer_context.csv
  category_dictionary.csv   (xlsx produced separately via openpyxl)
  source_statement_samples/ (paytm, phonepe, canara, unionbank CSVs)
  source_mapping.csv
  data_quality_report.csv
  README.md
"""

import argparse, csv, hashlib, json, math, os, random, re, sqlite3, uuid
from collections import defaultdict
from copy import deepcopy
from datetime import datetime, timedelta, timezone
from pathlib import Path
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

# ─────────────────────────────────────────────
# 0.  GLOBAL SEED & CONFIG
# ─────────────────────────────────────────────
SEED = 42
random.seed(SEED)

IST = timezone(timedelta(hours=5, minutes=30))

START_DATE = datetime(2023, 1, 1, tzinfo=IST)
END_DATE   = datetime(2026, 3, 31, tzinfo=IST)

N_CUSTOMERS    = 1_000
N_MERCHANTS    = 550
TARGET_ROWS    = 50_000

# ─────────────────────────────────────────────
# 1.  CATEGORY TAXONOMY
# ─────────────────────────────────────────────
TAXONOMY = {
    "Food": {
        "subcategories": ["Restaurant", "Cafe", "Food Delivery", "Grocery", "Snacks & Beverages"],
        "inclusion": "Eating out, ordering in, buying groceries or beverages",
        "exclusion": "Catering for business events → Business Expenses",
        "examples": ["Swiggy order", "Dominos pizza", "BigBasket grocery"]
    },
    "Transport": {
        "subcategories": ["Metro", "Bus", "Auto/Rickshaw", "Taxi/Cab", "Fuel", "Parking", "Toll"],
        "inclusion": "Any movement-related payment",
        "exclusion": "Long-distance travel booked as packages → Travel",
        "examples": ["Ola cab", "DMRC metro", "Indian Oil petrol", "NHAI toll"]
    },
    "Shopping": {
        "subcategories": ["Clothing", "Electronics", "Online Marketplace", "General Retail", "Household Goods"],
        "inclusion": "Retail purchases physical or online",
        "exclusion": "Grocery → Food; Pharmacy → Healthcare",
        "examples": ["Amazon order", "Myntra kurta", "Croma laptop"]
    },
    "Entertainment": {
        "subcategories": ["Movies", "OTT Subscription", "Gaming", "Events & Concerts"],
        "inclusion": "Leisure and recreation",
        "exclusion": "Sport equipment → Shopping",
        "examples": ["Netflix subscription", "BookMyShow ticket", "Steam game purchase"]
    },
    "Utilities": {
        "subcategories": ["Electricity", "Water", "Gas", "Mobile Recharge", "Internet/Broadband"],
        "inclusion": "Recurring utility and connectivity bills",
        "exclusion": "SaaS tools for business → Business Expenses",
        "examples": ["BESCOM bill", "Jio recharge", "Airtel broadband"]
    },
    "Healthcare": {
        "subcategories": ["Hospital", "Clinic/Consultation", "Pharmacy", "Diagnostic Lab"],
        "inclusion": "Medical expenses",
        "exclusion": "Gym/fitness → Personal Care",
        "examples": ["Apollo pharmacy", "Lal Path Lab test", "Max Hospital OPD"]
    },
    "Education": {
        "subcategories": ["Tuition/Course Fee", "Books & Stationery", "Online Learning", "Exam Fee"],
        "inclusion": "Learning and academic expenses",
        "exclusion": "Laptop for study → Shopping unless clearly educational context",
        "examples": ["Coursera subscription", "CBSE exam fee", "Amazon book"]
    },
    "Travel": {
        "subcategories": ["Flight", "Train", "Bus (intercity)", "Hotel", "Travel Package"],
        "inclusion": "Intercity or international travel and accommodation",
        "exclusion": "Local cab → Transport",
        "examples": ["IndiGo flight", "IRCTC train ticket", "OYO hotel"]
    },
    "Rent": {
        "subcategories": ["Residential Rent", "Commercial Rent", "Security Deposit"],
        "inclusion": "Regular rent and deposit payments",
        "exclusion": "Hotel stays → Travel",
        "examples": ["monthly rent to landlord", "office space rent"]
    },
    "Income": {
        "subcategories": ["Salary", "Freelance/Contract", "Business Receipt", "Interest Credit", "Other Income"],
        "inclusion": "Legitimate inflow of money as earnings",
        "exclusion": "Refunds, reversals, transfers, loan disbursements → respective categories",
        "examples": ["salary from employer", "freelance payment", "bank interest"]
    },
    "Money Transfer": {
        "subcategories": ["P2P Transfer", "Own Account Transfer", "Family Transfer", "Wallet Top-up"],
        "inclusion": "Transfer of money where no goods/services are exchanged",
        "exclusion": "Merchant payments disguised as P2P → appropriate category",
        "examples": ["sent to friend", "transfer to savings account", "Paytm wallet load"]
    },
    "Insurance": {
        "subcategories": ["Life Insurance", "Health Insurance", "Vehicle Insurance", "Other Insurance"],
        "inclusion": "Premium payments to insurers",
        "exclusion": "Claim receipts → Income (Other Income)",
        "examples": ["LIC premium", "ICICI Lombard car insurance", "Star Health premium"]
    },
    "Financial Services": {
        "subcategories": ["Bank Charges", "Loan Repayment", "Credit Card Bill", "Investment", "Interest Charge"],
        "inclusion": "Fees, EMIs, investments, and bank-related deductions",
        "exclusion": "Insurance premiums → Insurance",
        "examples": ["SBI EMI deduction", "HDFC credit card bill", "MF SIP debit", "bank SMS charge"]
    },
    "Personal Care": {
        "subcategories": ["Salon & Spa", "Gym & Fitness", "Cosmetics"],
        "inclusion": "Personal grooming, fitness, self-care",
        "exclusion": "Medicines → Healthcare",
        "examples": ["Cult.fit membership", "salon haircut", "Nykaa cosmetics"]
    },
    "Household Services": {
        "subcategories": ["Maid/Cook", "Electrician/Plumber", "Laundry", "Pest Control"],
        "inclusion": "Home maintenance and domestic help",
        "exclusion": "Furniture → Shopping",
        "examples": ["maid salary", "plumber repair", "UrbanClap service"]
    },
    "Taxes & Government": {
        "subcategories": ["Income Tax", "GST", "Property Tax", "Challan/Fine"],
        "inclusion": "Government dues and tax payments",
        "exclusion": "Government services fees that are closer to utilities",
        "examples": ["advance tax payment", "traffic challan", "municipal property tax"]
    },
    "Donations & Charity": {
        "subcategories": ["NGO/Charity", "Temple/Religious", "Crowdfunding"],
        "inclusion": "Voluntary non-commercial giving",
        "exclusion": "Gifts to individuals → Money Transfer",
        "examples": ["PM CARES donation", "temple donation", "Ketto campaign"]
    },
    "Cash Withdrawal": {
        "subcategories": ["ATM Withdrawal", "Cash at Counter"],
        "inclusion": "Physical cash taken from account",
        "exclusion": "CDM deposits → credit transaction",
        "examples": ["ATM withdrawal SBI", "cash withdrawal branch"]
    },
    "Other / Unknown": {
        "subcategories": ["Unclassified", "Ambiguous"],
        "inclusion": "Cannot be classified with available information",
        "exclusion": "Do not default here if sufficient information exists",
        "examples": ["generic UPI payment", "payment reference only"]
    }
}

TOP_CATEGORIES = list(TAXONOMY.keys())

# ─────────────────────────────────────────────
# 2.  MERCHANT UNIVERSE  (550+ synthetic identities)
# ─────────────────────────────────────────────

def build_merchant_universe():
    """Return list of merchant dicts with aliases."""
    merchants = []
    mid = 1

    def add(canonical, category, subcategory, aliases, upi_suffix=None, avg_amount=None, std_amount=None):
        nonlocal mid
        merchants.append({
            "merchant_id": f"M{mid:04d}",
            "canonical": canonical,
            "category": category,
            "subcategory": subcategory,
            "aliases": aliases,
            "upi_suffix": upi_suffix or canonical.lower().replace(" ","")[:12],
            "avg_amount": avg_amount or 250,
            "std_amount": std_amount or 100,
        })
        mid += 1

    # FOOD – Delivery
    add("Swiggy","Food","Food Delivery",["SWIGGY","Swiggy India","UPI/SWIGGY","SWIGGY ORDER","Swiggy Food Delivery"],"swiggy@icici",350,180)
    add("Zomato","Food","Food Delivery",["ZOMATO","Zomato Order","UPI/ZOMATO","ZOMATO INDIA","ZomatoFoodDelivery"],"zomato@axisbank",320,170)
    add("Dunzo","Food","Food Delivery",["DUNZO","Dunzo Daily","UPI/DUNZO","DUNZO DELIVERY"],"dunzo@ybl",280,140)
    add("Blinkit","Food","Grocery",["BLINKIT","Blinkit Delivery","BLINKIT QUICK","BlinkIt"],"blinkit@kotak",420,200)
    add("Zepto","Food","Grocery",["ZEPTO","Zepto Delivery","ZEPTO QUICK","ZeptoApp"],"zepto@paytm",380,190)
    add("Swiggy Instamart","Food","Grocery",["INSTAMART","Swiggy Instamart","SWIGGY INSTAMART"],"instamart@icici",450,220)

    # FOOD – Restaurants
    add("Domino's Pizza","Food","Restaurant",["DOMINOS","Domino's","DOMINOS PIZZA","Dominos India","PIZZA DOMINOS"],"dominos@hdfc",380,180)
    add("McDonald's","Food","Restaurant",["MCDONALDS","McDonald's","MCD","MCDONALD","McDONALDS INDIA"],"mcdonalds@sbi",280,120)
    add("KFC","Food","Restaurant",["KFC","KFC India","Kentucky Fried Chicken","KFC RESTAURANT"],"kfc@axis",320,140)
    add("Subway","Food","Restaurant",["SUBWAY","Subway India","SUBWAY RESTAURANT","SubwayFresh"],"subway@icici",220,90)
    add("Pizza Hut","Food","Restaurant",["PIZZA HUT","PizzaHut","PIZZAHUT","PIZZA HUT INDIA"],"pizzahut@ybl",350,160)
    add("Haldiram's","Food","Restaurant",["HALDIRAMS","Haldiram's","HALDIRAM","HaldiramsSnacks"],"haldirams@hdfc",180,80)
    add("Cafe Coffee Day","Food","Cafe",["CCD","CAFE COFFEE DAY","CafeKoffee","COFFEE DAY"],"ccd@canara",120,50)
    add("Starbucks","Food","Cafe",["STARBUCKS","Starbucks India","STARBUCKS COFFEE","StarBucks"],"starbucks@icici",280,100)
    add("Chaayos","Food","Cafe",["CHAAYOS","Chaayos Chai","CHAAYOS TEA","ChaayosCafe"],"chaayos@paytm",90,40)
    add("Biryani Blues","Food","Restaurant",["BIRYANI BLUES","BiryaniBlues","BIRYANI BLUE","biryaniblues"],"biryaniblues@okaxis",240,100)
    add("Meghana Foods","Food","Restaurant",["MEGHANA","Meghana Foods","MEGHANA RESTAURANT","MeghanaFoods"],"meghana@ybl",320,130)
    add("Paradise Biryani","Food","Restaurant",["PARADISE","Paradise Biryani","PARADISE RESTAURANT","ParadiseBiryani"],"paradise@hdfc",350,140)
    add("Saravana Bhavan","Food","Restaurant",["SARAVANA","Saravana Bhavan","SARAVANABHAVAN","Hotel Saravana"],"saravana@icici",200,80)
    add("Burger King","Food","Restaurant",["BURGER KING","BurgerKing","BURGERKING","BK India"],"burgerking@axis",250,100)
    add("Theobroma","Food","Cafe",["THEOBROMA","TheoBroma Cakes","THEOBROMA PATISSERIE"],"theobroma@hdfc",350,150)

    # FOOD – Grocery
    add("BigBasket","Food","Grocery",["BIGBASKET","Big Basket","BIGBASKET RETAIL","BigBasket Online","BB"],"bigbasket@hdfcbank",850,400)
    add("DMart","Food","Grocery",["DMART","D-Mart","D MART","AVENUE SUPERMARTS","Dmart Retail"],"dmart@sbi",1200,600)
    add("Reliance Fresh","Food","Grocery",["RELIANCE FRESH","RelianceFresh","RELIANCE RETAIL","Reliance Smart"],"reliancefresh@jio",650,300)
    add("Nature's Basket","Food","Grocery",["NATURES BASKET","Nature's Basket","NATURESBASKET","NaturesBasket"],"naturesbasket@icici",700,350)
    add("More Supermarket","Food","Grocery",["MORE","More Supermarket","MORE RETAIL","More Megastore"],"more@axis",550,250)
    add("Spencer's","Food","Grocery",["SPENCERS","Spencer's","SPENCERS RETAIL","SpencersStore"],"spencers@hdfc",600,280)

    # TRANSPORT – Ride-hail
    add("Ola","Transport","Taxi/Cab",["OLA","Ola Cabs","OLA CABS","OLA CAB","ANI Technologies"],"olacabs@hdfcbank",180,100)
    add("Uber","Transport","Taxi/Cab",["UBER","UberIndia","UBER INDIA","UBER TECHNOLOGIES","uber"],"uber@razorpay",190,110)
    add("Rapido","Transport","Auto/Rickshaw",["RAPIDO","Rapido Bike","RAPIDO BIKE","RapidoBike"],"rapido@ybl",60,30)
    add("BluSmart","Transport","Taxi/Cab",["BLUSMART","BluSmart Mobility","BLUSMART EV","BluSmartEV"],"blusmart@icici",200,90)
    add("Meru Cabs","Transport","Taxi/Cab",["MERU","Meru Cabs","MERU CAB","MeruCabs"],"merucabs@axis",220,110)
    add("InDrive","Transport","Taxi/Cab",["INDRIVE","InDrive India","IN DRIVE","indrive"],"indrive@paytm",160,80)

    # TRANSPORT – Metro / Transit
    add("Delhi Metro (DMRC)","Transport","Metro",["DMRC","Delhi Metro","DELHI METRO","DMRC CARD","DMRC RECHARGE"],"dmrc@axis",50,20)
    add("Mumbai Metro","Transport","Metro",["MUMBAI METRO","MumbaiMetro","MMRC","MMRDA METRO"],"mumbaimetro@sbi",40,15)
    add("Namma Metro (BMRCL)","Transport","Metro",["BMRCL","NAMMA METRO","Namma Metro","BANGALORE METRO"],"bmrcl@canara",45,18)
    add("BEST Bus","Transport","Bus",["BEST","BEST BUS","BEST BUSES MUMBAI","BEST Mumbai"],"best@sbi",20,8)
    add("DTC Bus","Transport","Bus",["DTC","DTC BUS","DELHI TRANSPORT","Delhi DTC Bus"],"dtc@axis",20,8)

    # TRANSPORT – Fuel
    add("Indian Oil","Transport","Fuel",["IOCL","Indian Oil","INDIAN OIL","IndianOil","IOC PETROL PUMP","IOCL FUEL"],"iocl@sbi",1800,800)
    add("HPCL","Transport","Fuel",["HPCL","HP Petrol","HINDUSTAN PETROLEUM","HP PETROL PUMP","HPCL FUEL"],"hpcl@axis",1750,790)
    add("BPCL","Transport","Fuel",["BPCL","Bharat Petroleum","BHARAT PETROL","BPCL FUEL","BP India"],"bpcl@hdfc",1800,810)
    add("Reliance Petroleum","Transport","Fuel",["RELIANCE PETROL","ReliancePetrol","RELIANCE FUEL"],"reliancepetrol@jio",1700,780)

    # TRANSPORT – Toll
    add("FASTag NHAI","Transport","Toll",["FASTAG","NHAI FASTAG","FASTag NHAI","FASTAG TOLL","FasTag Recharge"],"fastag@nhai",200,150)

    # SHOPPING – Online
    add("Amazon","Shopping","Online Marketplace",["AMAZON","Amazon India","AMAZON SELLER","AMAZON.IN","AMZ INDIA","AMAZON RETAIL"],"amazon@razorpay",1200,900)
    add("Flipkart","Shopping","Online Marketplace",["FLIPKART","Flipkart India","FKRT","FK ONLINE","FLIPKART INTERNET"],"flipkart@ybl",900,700)
    add("Meesho","Shopping","Online Marketplace",["MEESHO","Meesho India","MEESHO ONLINE","MeeshoApp"],"meesho@icici",400,250)
    add("Myntra","Shopping","Clothing",["MYNTRA","Myntra Fashion","MYNTRA ONLINE","MyntraDesign"],"myntra@hdfc",600,400)
    add("Ajio","Shopping","Clothing",["AJIO","Ajio Fashion","AJIO ONLINE","AJIO RETAIL"],"ajio@jio",500,350)
    add("Nykaa","Shopping","Cosmetics",["NYKAA","Nykaa Fashion","NYKAA COSMETICS","NykaaBeauty"],"nykaa@razorpay",450,250)

    # SHOPPING – Electronics
    add("Croma","Shopping","Electronics",["CROMA","Croma Store","CROMA RETAIL","CROMA ELECTRONICS","Infiniti Retail"],"croma@hdfc",5000,4000)
    add("Vijay Sales","Shopping","Electronics",["VIJAY SALES","VijayS","VIJAY ELECTRONIC","VijayElectronics"],"vijaysales@axis",4500,3500)
    add("Reliance Digital","Shopping","Electronics",["RELIANCE DIGITAL","RelianceDigital","RELIANCE DIGITAL STORE"],"reliancedigital@jio",4800,3800)

    # SHOPPING – General retail
    add("FabIndia","Shopping","Clothing",["FABINDIA","Fab India","FAB INDIA","FabindiaStore"],"fabindia@axis",700,400)
    add("Westside","Shopping","Clothing",["WESTSIDE","Westside Store","WESTSIDE RETAIL","Trent Westside"],"westside@hdfc",600,350)
    add("Pantaloons","Shopping","Clothing",["PANTALOONS","Pantaloon Fashion","PANTALOONS RETAIL"],"pantaloons@sbi",650,380)
    add("Puma","Shopping","Clothing",["PUMA","Puma India","PUMA STORE","PUMA RETAIL"],"puma@icici",2200,1200)
    add("Nike","Shopping","Clothing",["NIKE","Nike India","NIKE STORE","NikeIn"],"nike@razorpay",2500,1400)
    add("Decathlon","Shopping","Household Goods",["DECATHLON","Decathlon India","DECATHLON STORE","DecathlonIN"],"decathlon@hdfc",1800,1200)
    add("IKEA","Shopping","Household Goods",["IKEA","IKEA India","IKEA STORE","INGKA CENTRES"],"ikea@sbi",2500,2000)

    # UTILITIES
    add("BESCOM","Utilities","Electricity",["BESCOM","Bangalore Electricity","BESCOM BILL","BESCOM KEB"],"bescom@axis",1200,500)
    add("BSES Rajdhani","Utilities","Electricity",["BSES","BSES RAJDHANI","BSES DELHI","BSES YAMUNA"],"bses@axis",1100,450)
    add("Tata Power","Utilities","Electricity",["TATA POWER","TataPower","TATA ELECTRIC","TATA POWER DELHI"],"tatapower@hdfc",1300,550)
    add("MSEDCL","Utilities","Electricity",["MSEDCL","Maharashtra Electricity","MSEB","MAHADISCOM"],"msedcl@sbi",900,400)
    add("Jio","Utilities","Mobile Recharge",["JIO","Reliance Jio","JIO RECHARGE","JIO PREPAID","JIO POSTPAID","RJIL"],"jio@razorpay",599,200)
    add("Airtel","Utilities","Mobile Recharge",["AIRTEL","Bharti Airtel","AIRTEL RECHARGE","AIRTEL MOBILE","AIRTEL INDIA"],"airtel@airtel",599,200)
    add("Vi (Vodafone Idea)","Utilities","Mobile Recharge",["VI","Vodafone","IDEA","VI RECHARGE","VODAFONE IDEA","VIL"],"vi@icici",499,180)
    add("BSNL","Utilities","Mobile Recharge",["BSNL","BSNL MOBILE","BSNL RECHARGE","BhSNL"],"bsnl@sbi",199,80)
    add("Jio Fiber","Utilities","Internet/Broadband",["JIO FIBER","JioFiber","JIO BROADBAND","JIOFIBER"],"jiofiber@jio",699,100)
    add("Airtel Xstream","Utilities","Internet/Broadband",["AIRTEL XSTREAM","AirtelFiber","AIRTEL BROADBAND","AIRTEL FIBER"],"airtelfiber@airtel",699,100)
    add("ACT Fibernet","Utilities","Internet/Broadband",["ACT","ACT FIBERNET","ACT BROADBAND","ATRIA CONVERGENCE"],"act@hdfc",599,100)
    add("Mahanagar Gas","Utilities","Gas",["MGL","MAHANAGAR GAS","MAHANAGAR GAS UTILITY","MGL BILL"],"mgl@axis",800,300)
    add("Indraprastha Gas","Utilities","Gas",["IGL","INDRAPRASTHA GAS","IGL BILL","IGL CNG"],"igl@sbi",750,280)
    add("HPCL LPG","Utilities","Gas",["HPCL LPG","HP GAS","INDANE","Indian Oil LPG","HP GAS BOOK"],"hpclgas@hpcl",900,150)

    # ENTERTAINMENT
    add("Netflix","Entertainment","OTT Subscription",["NETFLIX","Netflix India","NETFLIX SUBSCRIPTION","Netflix.com"],"netflix@razorpay",649,150)
    add("Amazon Prime","Entertainment","OTT Subscription",["AMAZON PRIME","Prime Video","PRIME SUBSCRIPTION","AMZN PRIME"],"prime@razorpay",299,100)
    add("Disney+ Hotstar","Entertainment","OTT Subscription",["HOTSTAR","Disney Hotstar","DISNEY HOTSTAR","STAR INDIA","HOTSTAR PREMIUM"],"hotstar@axis",299,100)
    add("Sony LIV","Entertainment","OTT Subscription",["SONYLIV","Sony LIV","SONY LIV","SONY SUBSCRIPTION"],"sonyliv@sbi",299,100)
    add("Zee5","Entertainment","OTT Subscription",["ZEE5","ZEE SUBSCRIPTION","ZEE 5","ZEE ENTERTAINMENT"],"zee5@axis",149,50)
    add("BookMyShow","Entertainment","Movies",["BOOKMYSHOW","BookMyShow Cinema","BMS","BOOK MY SHOW","BMS CINEMA"],"bms@hdfc",280,120)
    add("PVR Cinemas","Entertainment","Movies",["PVR","PVR CINEMA","PVR PICTURES","PVRINOX","PVR INOX"],"pvr@hdfc",350,150)
    add("INOX","Entertainment","Movies",["INOX","INOX CINEMA","INOX LEISURE","INOX MOVIES"],"inox@axis",320,140)
    add("Steam","Entertainment","Gaming",["STEAM","Valve Steam","STEAM GAMES","VALVE"],"steam@razorpay",800,600)
    add("Google Play","Entertainment","Gaming",["GOOGLE PLAY","Play Store","GOOGLE PLAY STORE","GOOGLE ENTERTAINMENT"],"google@okaxis",200,150)
    add("Spotify","Entertainment","OTT Subscription",["SPOTIFY","Spotify India","SPOTIFY MUSIC","SPOTIFY PREMIUM"],"spotify@razorpay",119,30)
    add("Gaana","Entertainment","OTT Subscription",["GAANA","Gaana Music","GAANA PREMIUM","TIMES INTERNET GAANA"],"gaana@axis",99,30)

    # HEALTHCARE
    add("Apollo Pharmacy","Healthcare","Pharmacy",["APOLLO PHARMACY","Apollo Pharmacy","APOLLO DRUG","APOLLO HEALTH"],"apollopharma@hdfc",450,300)
    add("MedPlus","Healthcare","Pharmacy",["MEDPLUS","MedPlus Pharmacy","MED PLUS","MEDPLUS HEALTH"],"medplus@icici",350,250)
    add("NetMeds","Healthcare","Pharmacy",["NETMEDS","Netmeds Online","NET MEDS","NETMEDS.COM"],"netmeds@razorpay",400,280)
    add("PharmEasy","Healthcare","Pharmacy",["PHARMEASY","PharmEasy Online","PHARMEASY APP","API HOLDINGS"],"pharmeasy@ybl",380,270)
    add("1mg","Healthcare","Pharmacy",["1MG","1mg Health","TATA 1MG","1 MG"],"1mg@razorpay",420,300)
    add("Apollo Hospital","Healthcare","Hospital",["APOLLO HOSPITAL","Apollo Hospitals","APOLLO HOSPITALS","Apollo Health City"],"apollohosp@hdfc",8000,6000)
    add("Fortis Hospital","Healthcare","Hospital",["FORTIS","Fortis Hospital","FORTIS HEALTHCARE","FORTIS HOSPITALS"],"fortishosp@hdfc",7500,5500)
    add("Max Hospital","Healthcare","Hospital",["MAX HOSPITAL","Max Healthcare","MAX HEALTH","MAX SUPER SPECIALITY"],"maxhosp@axis",8500,6500)
    add("Lal PathLabs","Healthcare","Diagnostic Lab",["LAL PATHLABS","Lal Path Lab","LAL PATH LAB","DR LAL PATHLABS"],"lalpath@axis",600,400)
    add("Thyrocare","Healthcare","Diagnostic Lab",["THYROCARE","Thyrocare Technologies","THYROCARE TEST","THYROCARE LABS"],"thyrocare@hdfc",500,300)
    add("Practo","Healthcare","Clinic/Consultation",["PRACTO","Practo Consult","PRACTO ONLINE","PRACTO HEALTH"],"practo@razorpay",300,200)
    add("Cult.fit","Personal Care","Gym & Fitness",["CULT FIT","CultFit","CULT.FIT","CUREFIT","Cure.fit"],"cultfit@hdfc",1200,400)

    # EDUCATION
    add("Coursera","Education","Online Learning",["COURSERA","Coursera Online","COURSERA COURSE","COURSERA CERTIFICATE"],"coursera@razorpay",2000,1500)
    add("Udemy","Education","Online Learning",["UDEMY","Udemy Course","UDEMY LEARN","UDEMY ONLINE"],"udemy@razorpay",800,600)
    add("Byju's","Education","Online Learning",["BYJUS","Byju's","BYJU'S LEARNING","BYJU ONLINE"],"byjus@hdfc",3000,2000)
    add("Unacademy","Education","Online Learning",["UNACADEMY","Unacademy Learn","UNACADEMY SUBSCRIPTION","UNACADEMY PLUS"],"unacademy@axis",1500,1000)
    add("GATE Forum","Education","Exam Fee",["GATEFORUM","Gate Forum","GATE COACHING","GATE FORUM INSTITUTE"],"gateforum@sbi",8000,4000)
    add("Chegg India","Education","Online Learning",["CHEGG","Chegg India","CHEGG STUDY","CHEGG ONLINE"],"chegg@razorpay",600,300)
    add("Amazon Books","Education","Books & Stationery",["AMAZON BOOKS","Amazon Kindle","KINDLE","KINDLE UNLIMITED"],"kindle@razorpay",350,200)

    # TRAVEL
    add("IRCTC","Travel","Train",["IRCTC","Indian Railways","IRCTC TRAIN","IRCTC BOOKING","RAILWAY TICKET"],"irctc@sbi",800,600)
    add("IndiGo","Travel","Flight",["INDIGO","IndiGo Airlines","INDIGO FLIGHT","INTERGLOBE AVIATION","IndiGo Air"],"indigo@hdfc",4500,3000)
    add("Air India","Travel","Flight",["AIR INDIA","AirIndia","AI FLIGHT","AIR INDIA LIMITED"],"airindia@sbi",6000,4000)
    add("SpiceJet","Travel","Flight",["SPICEJET","Spice Jet","SPICE JET AIRLINE","SPICEJET AIR"],"spicejet@axis",3800,2500)
    add("MakeMyTrip","Travel","Travel Package",["MAKEMYTRIP","MakeMyTrip India","MMT","MAKE MY TRIP","MMT BOOKING"],"mmt@razorpay",12000,8000)
    add("Goibibo","Travel","Hotel",["GOIBIBO","Go Ibibo","GOIBIBO HOTEL","GOIBIBO BOOKING"],"goibibo@hdfc",5000,4000)
    add("OYO Hotels","Travel","Hotel",["OYO","OYO ROOMS","OYO HOTEL","ORAVEL STAYS"],"oyo@razorpay",1500,1200)
    add("Airbnb","Travel","Hotel",["AIRBNB","Airbnb India","AIRBNB STAY","AirBnB"],"airbnb@razorpay",4000,3000)
    add("Ola Trips","Travel","Travel Package",["OLA TRIPS","Ola Outstation","OLA OUTSTATION","OLA TRAVEL"],"olatrips@hdfc",2500,1500)
    add("Abhibus","Travel","Bus (intercity)",["ABHIBUS","Abhi Bus","ABHIBUS TICKET","ABHIBUSBOOKING"],"abhibus@razorpay",600,350)
    add("redBus","Travel","Bus (intercity)",["REDBUS","Red Bus","REDBUS TICKET","REDBUS BOOKING","redbus.in"],"redbus@hdfc",500,300)

    # INSURANCE
    add("LIC","Insurance","Life Insurance",["LIC","Life Insurance Corporation","LIC INDIA","LIC PREMIUM","LIC OF INDIA"],"lic@licindia",5000,3000)
    add("ICICI Lombard","Insurance","Vehicle Insurance",["ICICI LOMBARD","Lombard Insurance","ICICI LOMBARD GENERAL","ICICI INSUR"],"lombard@icici",8000,4000)
    add("Star Health","Insurance","Health Insurance",["STAR HEALTH","Star Health Insurance","STAR HEALTH INSUR","STAR HEALTH ALLIED"],"starhealth@axis",12000,6000)
    add("HDFC Life","Insurance","Life Insurance",["HDFC LIFE","HDFC LIFE INSURANCE","HDFC LIFE INSUR","HDFCLIFE"],"hdfc life@hdfc",6000,3000)
    add("Bajaj Allianz","Insurance","Vehicle Insurance",["BAJAJ ALLIANZ","Bajaj Insurance","BAJAJ ALLIANZ GENERAL","BajajAllianz"],"bajajgen@axis",7000,3500)

    # FINANCIAL SERVICES
    add("SBI Bank Charges","Financial Services","Bank Charges",["SBI CHARGES","STATE BANK CHARGES","SBI BANK CHARGE","SBI SERVICE CHARGE"],"",50,30)
    add("HDFC Bank Charges","Financial Services","Bank Charges",["HDFC CHARGES","HDFC BANK CHARGE","HDFC SERVICE FEE","HDFC ANNUAL FEE"],"",250,200)
    add("Zerodha","Financial Services","Investment",["ZERODHA","Zerodha Broking","ZERODHA INVEST","ZERODHA BROKERAGE"],"zerodha@hdfc",5000,8000)
    add("Groww","Financial Services","Investment",["GROWW","Groww Invest","GROWW MF","GROWW STOCKS","GROWW APP"],"groww@axis",3000,5000)
    add("Kuvera","Financial Services","Investment",["KUVERA","Kuvera MF","KUVERA FUNDS","KUVERA APP"],"kuvera@axis",2000,4000)
    add("Coin by Zerodha","Financial Services","Investment",["COIN","ZERODHA COIN","COIN MF","ZERODHA COIN MF"],"coin@hdfc",2000,4000)
    add("CRED","Financial Services","Credit Card Bill",["CRED","CRED App","CRED BILL","CRED PAYMENTS","CREDITAPP"],"cred@razorpay",8000,6000)
    add("Paytm Postpaid","Financial Services","Loan Repayment",["PAYTM POSTPAID","PaytmPostpaid","PAYTM PSTPD","PAYTM CREDIT"],"paytmpostpaid@paytm",1000,800)

    # GOVERNMENT / TAXES
    add("Income Tax India","Taxes & Government","Income Tax",["INCOME TAX","INCOME TAX INDIA","IT DEPT","NSDL TAX","INCOME TAX PAYMENT"],"incometax@nsdl",15000,20000)
    add("Municipal Corporation","Taxes & Government","Property Tax",["MCGM","BBMP","MCGM PROPERTY TAX","BBMP TAX","BMC TAX"],"mcgm@axis",5000,4000)
    add("Traffic Police (e-Challan)","Taxes & Government","Challan/Fine",["ECHALLAN","E-CHALLAN","TRAFFIC CHALLAN","TRAFFIC FINE","ECHALLAN POLICE"],"echallan@sbi",500,300)

    # DONATIONS
    add("PM CARES Fund","Donations & Charity",["NGO/Charity"],["PM CARES","PMCARES","PM CARE FUND","PM CARES DONATION"],"pmcares@sbi",1000,900)
    add("CRY India","Donations & Charity","NGO/Charity",["CRY","CRY INDIA","CHILD RIGHTS","CRY DONATION"],"cry@axis",500,400)
    add("Ketto","Donations & Charity","Crowdfunding",["KETTO","Ketto Crowdfunding","KETTO CAMPAIGN","KETTO DONATION"],"ketto@razorpay",300,250)

    # PERSONAL CARE
    add("Lakme Salon","Personal Care","Salon & Spa",["LAKME SALON","Lakmé","LAKME","Lakme Beauty Salon"],"lakmesalon@hdfc",600,300)
    add("Naturals Salon","Personal Care","Salon & Spa",["NATURALS","Naturals Salon","NATURALS BEAUTY","Naturals Beauty Salon"],"naturals@axis",400,200)
    add("VLCC","Personal Care","Salon & Spa",["VLCC","VLCC Wellness","VLCC BEAUTY","VLCCWellness"],"vlcc@hdfc",700,350)

    # HOUSEHOLD SERVICES
    add("UrbanCompany","Household Services","Electrician/Plumber",["URBANCOMPANY","Urban Company","URBANCLAP","URBAN CLAP","UrbanClap"],"urbancompany@razorpay",500,300)
    add("Mr. Right","Household Services","Electrician/Plumber",["MR RIGHT","Mr.Right Services","MRRIGHT","Mr Right"],"mrright@axis",400,250)

    # P2P (Generic synthetic individuals)
    for i, name in enumerate([
        "Rahul Sharma", "Priya Patel", "Amit Kumar", "Sunita Verma",
        "Rohan Singh", "Anjali Gupta", "Vikram Mehta", "Deepika Nair",
        "Suresh Reddy", "Kavitha Rao", "Arjun Kapoor", "Neha Joshi",
        "Ravi Shankar", "Pooja Agarwal", "Kiran Bhat", "Meera Pillai",
        "Tarun Das", "Smita Yadav", "Nikhil Malhotra", "Arjun Example",
        "Manish Tiwari", "Rekha Saxena", "Aditya Choudhary", "Swati Banerjee",
        "Vinod Nambiar", "Seema Dubey", "Gopal Prasad", "Ananya Chatterjee",
        "Harsh Sinha", "Lakshmi Subramaniam", "Rajesh Kulkarni", "Usha Iyer",
        "Param Singh", "Kamla Devi", "Saurabh Tripathi", "Bhavna Shah",
        "Chirag Pandya", "Nalini Menon", "Sanjay Jain", "Alka Mittal",
    ], start=1):
        first, last = name.split()
        upi = f"{first.lower()}{random.randint(10,99)}@{random.choice(['okaxis','ybl','okhdfcbank','paytm','oksbi'])}"
        add(name, "Money Transfer", "P2P Transfer",
            [name, name.upper(), f"{first} {last}", f"{first.lower()}_{last.lower()}"],
            upi, 800, 700)

    # Employers (Income)
    for name, alias_list in [
        ("Acme Technologies Pvt Ltd",["ACME TECH","ACME TECHNOLOGIES","ACMETEK","ACME SALARY"]),
        ("BrightPath Consulting",["BRIGHTPATH","BRIGHT PATH","BRIGHTPATH CONSULTING","BPCL SALARY"]),
        ("StellarSoft Solutions",["STELLARSOFT","STELLAR SOFT","STELLAR SOFTWARE","STELLARSOFT SALARY"]),
        ("IndiaFirst Fintech",["INDIAFIRST","INDIA FIRST","INDIAFIRSTFIN","IFF SALARY"]),
        ("GreenLeaf Analytics",["GREENLEAF","GREEN LEAF ANALYTICS","GLA SALARY","GREENLEAFANALYTICS"]),
        ("Prakash Enterprises",["PRAKASH ENT","PRAKASH ENTERPRISES","PRAKASH SALARY","PRAKASH EMP"]),
    ]:
        add(name, "Income", "Salary", alias_list, "", 45000, 15000)

    # ATM / Cash
    add("SBI ATM","Cash Withdrawal","ATM Withdrawal",["SBI ATM","STATE BANK ATM","SBI CASH","SBI ATM WDL"],"",3000,2000)
    add("HDFC ATM","Cash Withdrawal","ATM Withdrawal",["HDFC ATM","HDFC BANK ATM","HDFC CASH WDL"],"",3000,2000)
    add("ICICI ATM","Cash Withdrawal","ATM Withdrawal",["ICICI ATM","ICICI BANK ATM","ICICI CASH"],"",3000,2000)

    # Generic / Unknown (for UNKNOWN category)
    add("Unknown Merchant","Other / Unknown","Unclassified",["UPI PAYMENT","PAYMENT","MERCHANT","COUNTERPARTY","UPI TRANSFER"],"",500,400)

    return merchants

MERCHANT_UNIVERSE = build_merchant_universe()

# index for fast lookup
MERCHANT_BY_ID    = {m["merchant_id"]: m for m in MERCHANT_UNIVERSE}
MERCHANT_BY_CAT   = defaultdict(list)
for m in MERCHANT_UNIVERSE:
    MERCHANT_BY_CAT[m["category"]].append(m)

# ─────────────────────────────────────────────
# 3.  CUSTOMER PROFILES
# ─────────────────────────────────────────────
CITIES = [
    "Mumbai","Delhi","Bengaluru","Hyderabad","Chennai","Kolkata","Pune",
    "Ahmedabad","Jaipur","Surat","Lucknow","Kanpur","Nagpur","Indore","Bhopal"
]
BANKS     = ["SBI","HDFC","ICICI","Axis","Canara","Union Bank","Kotak","PNB"]
PLATFORMS = ["Paytm","PhonePe","Canara Bank","Union Bank"]

INCOME_BRACKETS = [
    (20000, 40000),
    (40000, 70000),
    (70000, 120000),
    (120000, 250000),
]

def generate_customers(n=N_CUSTOMERS):
    customers = []
    for i in range(n):
        bracket = random.choices(INCOME_BRACKETS, weights=[30,40,20,10])[0]
        salary  = round(random.uniform(*bracket), -2)   # round to nearest 100
        plat    = random.choices(PLATFORMS, weights=[25,35,20,20])[0]
        customers.append({
            "customer_id"    : f"CUST{i+1:05d}",
            "city"           : random.choice(CITIES),
            "primary_bank"   : random.choice(BANKS),
            "primary_platform": plat,
            "monthly_income" : salary,
            "tenant"         : random.random() < 0.55,
            "has_vehicle"    : random.random() < 0.40,
            "has_kids"       : random.random() < 0.35,
            "freelancer"     : random.random() < 0.15,
            "investor"       : random.random() < 0.30,
        })
    return customers

CUSTOMERS = generate_customers()

# ─────────────────────────────────────────────
# 4.  AMOUNT GENERATORS (realistic distributions)
# ─────────────────────────────────────────────
def realistic_amount(base_avg, base_std, decimals_ok=True):
    """Draw from a log-normal-ish distribution centred around base_avg."""
    raw = abs(random.gauss(base_avg, base_std))
    raw = max(1.0, raw)
    if not decimals_ok or random.random() < 0.4:
        return round(raw, 0)
    # Apply common price endings
    endings = [0.0, 0.0, 0.0, 0.5, 0.99, 0.95, 0.49, 0.25, 0.75]
    frac    = random.choice(endings)
    base    = math.floor(raw)
    return round(base + frac, 2)

def amount_for_merchant(m, jitter=0.3):
    """Return a realistic amount for a merchant with some jitter."""
    avg  = m["avg_amount"]
    std  = m["std_amount"] * (1 + jitter * (random.random() - 0.5))
    return realistic_amount(avg, std)

# ─────────────────────────────────────────────
# 5.  DESCRIPTION TEMPLATES
# ─────────────────────────────────────────────
UPI_BANKS_SUFFIX = ["@ybl","@okaxis","@okhdfcbank","@oksbi","@axisbank",
                    "@hdfcbank","@icici","@sbi","@paytm","@jio","@razorpay",
                    "@apl","@unionbank","@canara","@indianbank"]

def synthetic_upi_id(name_hint=""):
    base = re.sub(r"[^a-z0-9]","", name_hint.lower())[:8] if name_hint else ""
    if not base:
        base = "".join(random.choices("abcdefghijklmnopqrstuvwxyz",k=6))
    suffix = random.choice(UPI_BANKS_SUFFIX)
    return base + str(random.randint(10,999)) + suffix

def synthetic_utr():
    return "".join([str(random.randint(0,9)) for _ in range(12)])

def synthetic_txn_ref():
    prefix = random.choice(["UPI","T","REF","TXN","IMP","NEFT"])
    return prefix + "".join([str(random.randint(0,9)) for _ in range(10)])

NOISE_WORDS  = ["PYMT","PMT","BILL","ONLINE","APP","INDIA","PVT","LTD","STORE","SHOP"]
HINGLISH     = [
    "chai aur snacks","grocery ka bill","kal ka cab payment","monthly rent payment",
    "ghar ka saman","khana order kiya","movie ticket","salary credited","bijli ka bill",
    "friend ko paisa bheja","dawa kharidi","metro card recharge","gym membership",
    "book order","weekend trip","online shopping","subscription renew",
]

def pick_alias(merchant):
    return random.choice(merchant["aliases"] + [merchant["canonical"]])

def upi_description(merchant, platform, txn_type):
    alias = pick_alias(merchant)
    ref   = synthetic_txn_ref()
    styles = [
        f"UPI/{'DR' if txn_type=='DEBIT' else 'CR'}/{ref[:4]}/{alias}",
        f"UPI-{alias.replace(' ','-')}-{ref[:6]}",
        f"UPI/{alias}/{ref}",
        f"UPI PAYMENT TO {alias}",
        f"{alias}/UPI/{ref[:8]}",
        f"UPI DEBIT {alias}" if txn_type=="DEBIT" else f"UPI CREDIT {alias}",
        f"UPI/{ref[:4]}/{alias.upper()}",
        f"Paid to {alias} via UPI",
        f"UPI-{platform.upper()}-{ref[:6]}",
    ]
    desc = random.choice(styles)
    # occasional noise / truncation
    if random.random() < 0.08 and len(desc) > 12:
        desc = desc[:random.randint(10, max(11, len(desc)-2))]
    if random.random() < 0.05:
        desc = desc.upper()
    if random.random() < 0.05:
        desc = desc.lower()
    return desc

def neft_description(merchant, txn_type):
    alias = pick_alias(merchant)
    ref   = synthetic_utr()
    direction = "CR" if txn_type=="CREDIT" else "DR"
    styles = [
        f"NEFT {direction} {alias} {ref}",
        f"NEFT/{direction}/{alias}/{ref}",
        f"NEFT CREDIT-{alias}-UTR{ref}" if txn_type=="CREDIT" else f"NEFT DEBIT-{alias}",
        f"NEFT {alias}",
    ]
    return random.choice(styles)

def imps_description(merchant, txn_type):
    alias = pick_alias(merchant)
    ref   = synthetic_txn_ref()
    styles = [
        f"IMPS/P2A/{alias}/{ref[:8]}",
        f"IMPS CR {alias} {ref[:6]}" if txn_type=="CREDIT" else f"IMPS DR {alias}",
        f"IMPS/{alias}",
    ]
    return random.choice(styles)

def pos_description(merchant):
    alias = pick_alias(merchant)
    styles = [
        f"POS {random.randint(1000,9999)} {alias}",
        f"CARD PURCHASE {alias}",
        f"POS DEBIT {alias}",
        f"DEBIT CARD {alias}",
        f"POS/{alias}/{random.randint(10000,99999)}",
    ]
    return random.choice(styles)

def atm_description():
    return random.choice([
        f"ATM WDL {random.randint(1000,9999)} BANGALORE",
        f"ATM WITHDRAWAL {random.randint(100000,999999)}",
        f"CASH WITHDRAWAL ATM",
        f"SBI ATM {random.randint(10000,99999)}",
        f"ATM/WITHDRAWAL/{random.randint(10000,99999)}",
    ])

def salary_description(employer_alias):
    styles = [
        f"NEFT CR SALARY {employer_alias}",
        f"SALARY CREDIT {employer_alias}",
        f"SAL/{employer_alias}/{random.randint(2023,2026)}{random.randint(1,12):02d}",
        f"CREDIT SALARY {employer_alias}",
        f"{employer_alias} SALARY CREDIT",
        f"IMPS CR SALARY {employer_alias}",
    ]
    return random.choice(styles)

def refund_description(original_merchant_alias):
    styles = [
        f"REFUND/{original_merchant_alias}/{synthetic_txn_ref()[:6]}",
        f"UPI CR REFUND {original_merchant_alias}",
        f"REFUND FROM {original_merchant_alias}",
        f"ORDER REFUND {original_merchant_alias}",
        f"CANCELLATION REFUND {original_merchant_alias}",
        f"REVERSAL {original_merchant_alias}",
        f"REFUND-{original_merchant_alias.upper().replace(' ','-')}",
    ]
    return random.choice(styles)

def reversal_description(original_ref):
    return random.choice([
        f"REVERSAL OF {original_ref}",
        f"TXN REVERSAL {original_ref}",
        f"FAILED TXN REVERSAL/{original_ref}",
        f"UPI CR REVERSAL {original_ref[:6]}",
    ])

def generic_description():
    return random.choice([
        "UPI PAYMENT","PAYMENT","BANK TRANSFER","TRANSACTION",
        "ONLINE PAYMENT","NEFT TRANSFER","IMPS PAYMENT",
        random.choice(HINGLISH),
        f"UPI/{synthetic_txn_ref()[:8]}",
        "DEBIT","CREDIT","TRANSFER",
        "",   # fully blank
    ])

def build_description(merchant, platform, txn_type, is_atm=False, is_salary=False,
                      is_refund=False, orig_alias="", orig_ref="", is_reversal=False):
    if is_atm:
        return atm_description()
    if is_salary:
        return salary_description(pick_alias(merchant))
    if is_refund:
        return refund_description(orig_alias or pick_alias(merchant))
    if is_reversal:
        return reversal_description(orig_ref or synthetic_txn_ref())
    # Normal transaction
    method = random.choices(
        ["upi","neft","imps","pos","generic"],
        weights=[55, 15, 10, 10, 10]
    )[0]
    if method == "upi"    : return upi_description(merchant, platform, txn_type)
    if method == "neft"   : return neft_description(merchant, txn_type)
    if method == "imps"   : return imps_description(merchant, txn_type)
    if method == "pos"    : return pos_description(merchant)
    return generic_description()

# ─────────────────────────────────────────────
# 6.  SOURCE LABEL GENERATORS
# ─────────────────────────────────────────────
PAYTM_LABELS  = {
    "Food":["Food & Drinks","Restaurants","Grocery"],
    "Transport":["Travel","Transport","Fuel"],
    "Shopping":["Shopping","Online Shopping"],
    "Utilities":["Recharge & Bills","Mobile Recharge","Electricity"],
    "Entertainment":["Entertainment","Movies"],
    "Healthcare":["Medical","Health"],
    "Education":["Education"],
    "Travel":["Travel","Hotel"],
    "Rent":["Rent"],
    "Income":["Money Received","Credit"],
    "Money Transfer":["Send Money","Transfer"],
    "Insurance":["Insurance"],
    "Financial Services":["Bank & Finance","Credit Card"],
    "Personal Care":["Personal Care"],
    "Household Services":["Home Services"],
    "Taxes & Government":["Government"],
    "Donations & Charity":["Charity"],
    "Cash Withdrawal":["ATM"],
    "Other / Unknown":[None,"Others","Miscellaneous"],
}
PHONEPE_LABELS = {
    "Food":["Food","Grocery"],
    "Transport":["Transport","Travel & Transport"],
    "Shopping":["Shopping"],
    "Utilities":["Recharge & Bill Payment","Utilities"],
    "Entertainment":["Entertainment"],
    "Healthcare":["Healthcare & Wellness"],
    "Education":["Education"],
    "Travel":["Travel"],
    "Rent":["Rent"],
    "Income":["Received Money","Income"],
    "Money Transfer":["Transfer","Friends & Family"],
    "Insurance":["Insurance"],
    "Financial Services":["Finance","Investments"],
    "Personal Care":["Self Care"],
    "Household Services":["Home"],
    "Taxes & Government":["Government & Taxes"],
    "Donations & Charity":["Donations"],
    "Cash Withdrawal":["ATM Withdrawal"],
    "Other / Unknown":[None],
}

def source_label(platform, category):
    if platform == "Paytm":
        opts = PAYTM_LABELS.get(category, [None])
    elif platform == "PhonePe":
        opts = PHONEPE_LABELS.get(category, [None])
    else:
        opts = [None]  # Banks typically don't provide source labels
    choice = random.choice(opts)
    if random.random() < 0.20:  # 20% missing
        return None
    return choice

# ─────────────────────────────────────────────
# 7.  CORE TRANSACTION ROW BUILDER
# ─────────────────────────────────────────────
_txn_counter = 0

def next_txn_id():
    global _txn_counter
    _txn_counter += 1
    return f"SS{_txn_counter:07d}"

def random_timestamp(start=START_DATE, end=END_DATE, night_boost=False):
    delta = (end - start).total_seconds()
    secs  = random.random() * delta
    ts    = start + timedelta(seconds=secs)
    if night_boost and random.random() < 0.3:
        # late night: 23:00 – 02:00
        ts = ts.replace(hour=random.choice([23,0,1,2]),
                        minute=random.randint(0,59),
                        second=random.randint(0,59))
    return ts.strftime("%Y-%m-%dT%H:%M:%S+05:30")

def build_row(
    customer, merchant, txn_type="DEBIT", timestamp=None,
    amount=None, description=None, upi_id=None, utr=None,
    is_atm=False, is_salary=False, is_refund=False,
    orig_alias="", orig_ref="", is_reversal=False,
    platform=None, missing_name_prob=0.05,
    missing_upi_prob=0.35, missing_utr_prob=0.25,
    missing_desc_prob=0.04
):
    platform  = platform or customer["primary_platform"]
    txn_id    = next_txn_id()
    ts        = timestamp or random_timestamp()

    # merchant name (with controlled missingness)
    name_val  = None
    if not is_atm and not is_salary:
        if random.random() > missing_name_prob:
            name_val = pick_alias(merchant)
    elif is_salary:
        name_val = pick_alias(merchant) if random.random() > 0.05 else None
    elif is_atm:
        name_val = None   # ATM usually has no counterparty name

    # UPI ID
    upi_val = None
    if merchant.get("upi_suffix") and not is_atm and random.random() > missing_upi_prob:
        upi_val = merchant["upi_suffix"] if "@" in merchant["upi_suffix"] else None
        if upi_val is None and random.random() < 0.3:
            upi_val = synthetic_upi_id(merchant["canonical"][:8])

    # UTR
    utr_val = utr
    if utr_val is None and random.random() > missing_utr_prob:
        utr_val = synthetic_utr()

    # Amount
    amt = amount if amount is not None else amount_for_merchant(merchant)
    amt = round(max(1.0, amt), 2)

    # Description
    if random.random() < missing_desc_prob:
        desc = None
    elif description:
        desc = description
    else:
        desc = build_description(
            merchant, platform, txn_type,
            is_atm=is_atm, is_salary=is_salary,
            is_refund=is_refund, orig_alias=orig_alias,
            orig_ref=orig_ref, is_reversal=is_reversal
        )

    slabel = source_label(platform, merchant["category"])

    return {
        "transaction_id"  : txn_id,
        "timestamp"       : ts,
        "name"            : name_val,
        "upi_id"          : upi_val,
        "utr_no"          : utr_val,
        "type"            : txn_type,
        "amount"          : amt,
        "source_label"    : slabel,
        "description"     : desc,
        "source_platform" : platform,
        # internal fields (stripped before canonical export)
        "_customer_id"    : customer["customer_id"],
        "_merchant_id"    : merchant["merchant_id"],
        "_category"       : merchant["category"],
        "_subcategory"    : merchant["subcategory"],
        "_is_refund"      : False,
        "_is_reversal"    : False,
        "_is_duplicate"   : False,
        "_is_anomalous"   : False,
        "_is_recurring"   : False,
        "_is_split"       : False,
        "_difficulty"     : "EASY",
        "_orig_txn_id"    : None,
        "_dup_group_id"   : None,
        "_anomaly_type"   : None,
    }

# ─────────────────────────────────────────────
# 8.  CATEGORY-SPECIFIC TRANSACTION GENERATORS
# ─────────────────────────────────────────────

def gen_ordinary(customer, n=1):
    """Generate n ordinary routine transactions for a customer."""
    rows = []
    # Weighted category draw (realistic frequency)
    cat_weights = {
        "Food":20, "Transport":15, "Shopping":10, "Utilities":8,
        "Entertainment":5, "Healthcare":4, "Education":3, "Travel":3,
        "Rent":4, "Money Transfer":8, "Income":5, "Insurance":2,
        "Financial Services":5, "Personal Care":2, "Household Services":2,
        "Taxes & Government":1, "Donations & Charity":1,
        "Cash Withdrawal":3, "Other / Unknown":2
    }
    cats   = list(cat_weights.keys())
    wts    = list(cat_weights.values())
    for _ in range(n):
        cat  = random.choices(cats, weights=wts)[0]
        pool = MERCHANT_BY_CAT.get(cat)
        if not pool:
            continue
        merch = random.choice(pool)
        txn_t = "CREDIT" if cat in ("Income",) else "DEBIT"
        if cat == "Money Transfer":
            txn_t = random.choice(["CREDIT","DEBIT"])
        row = build_row(customer, merch, txn_type=txn_t,
                        is_salary=(cat=="Income" and merch["subcategory"]=="Salary"))
        rows.append(row)
    return rows

def gen_recurring(customer):
    """Generate recurring monthly transactions for a customer: salary, rent, utilities."""
    rows = []
    # Salary (monthly)
    employer_pool = MERCHANT_BY_CAT.get("Income", [])
    employer      = random.choice(employer_pool) if employer_pool else None
    salary_amount = customer["monthly_income"]

    # Rent (if tenant)
    landlord_m = {
        "merchant_id":"MRENT","canonical":"Landlord",
        "aliases":["Landlord","RENT PAYMENT","Monthly Rent",
                   random.choice(["Sharma Ji","Patel Sahab","Iyer Sir","Gupta Ji",
                                  "Verma House","Singh Properties","Reddy Residency"])],
        "category":"Rent","subcategory":"Residential Rent",
        "upi_suffix": synthetic_upi_id("landlord"),
        "avg_amount": customer["monthly_income"] * random.uniform(0.25, 0.45),
        "std_amount": 500,
    }
    rent_amount = round(landlord_m["avg_amount"], -2)

    # Bill merchants
    bill_pool = MERCHANT_BY_CAT.get("Utilities",[])

    # Generate 2 years of monthly data for this customer
    base_ts = START_DATE + timedelta(days=random.randint(0,90))
    for month_offset in range(random.randint(10, 30)):   # 10–30 months
        mo_ts    = base_ts + timedelta(days=30*month_offset + random.randint(-3,3))
        if mo_ts > END_DATE: break
        ts_str   = mo_ts.strftime("%Y-%m-%dT%H:%M:%S+05:30")

        # Salary
        if employer:
            sal_amt = round(salary_amount * random.uniform(0.97, 1.03), 2)
            r = build_row(customer, employer, txn_type="CREDIT",
                          timestamp=ts_str, amount=sal_amt, is_salary=True)
            r["_is_recurring"] = True
            rows.append(r)

        # Rent
        if customer["tenant"]:
            r = build_row(customer, landlord_m, txn_type="DEBIT",
                          timestamp=ts_str,
                          amount=round(rent_amount * random.uniform(0.99,1.01),-0),
                          description=random.choice([
                              "Monthly rent payment","RENT TRANSFER","rent paid",
                              f"Rent {mo_ts.strftime('%b %Y')}","House rent"
                          ]))
            r["_is_recurring"] = True
            r["_category"] = "Rent"
            rows.append(r)

        # Utility bills (1-3 per month)
        for _ in range(random.randint(1,3)):
            if not bill_pool: break
            bm = random.choice(bill_pool)
            r  = build_row(customer, bm, txn_type="DEBIT", timestamp=ts_str)
            r["_is_recurring"] = True
            rows.append(r)

    return rows

def gen_refund_pair(customer):
    """Generate an original purchase + refund(s)."""
    pairs = []
    # pick a shoppable merchant
    cat   = random.choice(["Food","Shopping","Travel","Entertainment","Healthcare"])
    pool  = MERCHANT_BY_CAT.get(cat,[])
    if not pool: return pairs
    merch = random.choice(pool)

    orig_ts  = random_timestamp()
    orig_amt = amount_for_merchant(merch)
    orig_row = build_row(customer, merch, txn_type="DEBIT",
                         timestamp=orig_ts, amount=orig_amt)
    orig_row["_category"] = cat
    pairs.append(orig_row)

    # Refund delay: 1 – 21 days
    delay    = timedelta(days=random.randint(1,21), hours=random.randint(0,23))
    orig_dt  = datetime.fromisoformat(orig_ts)
    refund_dt = orig_dt + delay
    if refund_dt > END_DATE: refund_dt = orig_dt + timedelta(hours=2)
    refund_ts = refund_dt.strftime("%Y-%m-%dT%H:%M:%S+05:30")

    refund_type = random.choice(["full","partial","multi"])

    if refund_type == "full":
        ref_amt = orig_amt
        r_row   = build_row(customer, merch, txn_type="CREDIT",
                            timestamp=refund_ts, amount=ref_amt,
                            is_refund=True,
                            orig_alias=pick_alias(merch))
        r_row["_is_refund"]   = True
        r_row["_orig_txn_id"] = orig_row["transaction_id"]
        r_row["_category"]    = cat
        pairs.append(r_row)

    elif refund_type == "partial":
        ref_amt = round(orig_amt * random.uniform(0.2, 0.8), 2)
        r_row   = build_row(customer, merch, txn_type="CREDIT",
                            timestamp=refund_ts, amount=ref_amt,
                            is_refund=True, orig_alias=pick_alias(merch))
        r_row["_is_refund"]   = True
        r_row["_orig_txn_id"] = orig_row["transaction_id"]
        r_row["_category"]    = cat
        pairs.append(r_row)

    else:  # multi-refund
        total = orig_amt
        issued = 0.0
        for _ in range(random.randint(2,3)):
            share   = round(total * random.uniform(0.15, 0.40), 2)
            issued += share
            if issued > total: share = round(total - (issued - share), 2)
            r_row = build_row(customer, merch, txn_type="CREDIT",
                              timestamp=refund_ts, amount=share,
                              is_refund=True, orig_alias=pick_alias(merch))
            r_row["_is_refund"]   = True
            r_row["_orig_txn_id"] = orig_row["transaction_id"]
            r_row["_category"]    = cat
            pairs.append(r_row)
            refund_ts = (datetime.fromisoformat(refund_ts) +
                         timedelta(days=random.randint(1,5))).strftime("%Y-%m-%dT%H:%M:%S+05:30")
            if issued >= total: break

    return pairs

def gen_reversal(customer):
    """Failed transaction + reversal credit."""
    pool  = random.choice(list(MERCHANT_BY_CAT.values()))
    merch = random.choice(pool) if pool else MERCHANT_UNIVERSE[0]
    ts1   = random_timestamp()
    dt1   = datetime.fromisoformat(ts1)
    ts2   = (dt1 + timedelta(minutes=random.randint(5,120))).strftime("%Y-%m-%dT%H:%M:%S+05:30")
    amt   = amount_for_merchant(merch)
    orig  = build_row(customer, merch, txn_type="DEBIT", timestamp=ts1, amount=amt)
    orig["_category"] = merch["category"]
    rev_desc = reversal_description(orig["transaction_id"])
    rev   = build_row(customer, merch, txn_type="CREDIT", timestamp=ts2, amount=amt,
                      description=rev_desc, is_reversal=True,
                      orig_ref=orig["transaction_id"])
    rev["_is_reversal"]  = True
    rev["_orig_txn_id"]  = orig["transaction_id"]
    rev["_category"]     = merch["category"]
    return [orig, rev]

def gen_duplicate(customer):
    """Exact or near-exact duplicate pair."""
    pool  = random.choice(list(MERCHANT_BY_CAT.values()))
    merch = random.choice(pool) if pool else MERCHANT_UNIVERSE[0]
    ts1   = random_timestamp()
    amt   = amount_for_merchant(merch)
    desc  = build_description(merch, customer["primary_platform"], "DEBIT")
    utr   = synthetic_utr()

    orig  = build_row(customer, merch, txn_type="DEBIT", timestamp=ts1,
                      amount=amt, description=desc, utr=utr)
    orig["_category"] = merch["category"]

    dup_type = random.choice(["exact","shifted_ts","diff_desc","no_utr","cross_platform"])
    if dup_type == "exact":
        dup = deepcopy(orig)
        dup["transaction_id"] = next_txn_id()
    elif dup_type == "shifted_ts":
        dt1 = datetime.fromisoformat(ts1)
        ts2 = (dt1 + timedelta(minutes=random.randint(1,10))).strftime("%Y-%m-%dT%H:%M:%S+05:30")
        dup = build_row(customer, merch, txn_type="DEBIT", timestamp=ts2,
                        amount=amt, description=desc, utr=utr)
    elif dup_type == "diff_desc":
        dup_desc = build_description(merch, customer["primary_platform"], "DEBIT")
        dup = build_row(customer, merch, txn_type="DEBIT", timestamp=ts1,
                        amount=amt, description=dup_desc, utr=utr)
    elif dup_type == "no_utr":
        dup = build_row(customer, merch, txn_type="DEBIT", timestamp=ts1,
                        amount=amt, description=desc, utr=None)
    else:  # cross-platform
        alt_plat = random.choice([p for p in PLATFORMS if p != customer["primary_platform"]])
        dup = build_row(customer, merch, txn_type="DEBIT", timestamp=ts1,
                        amount=amt, description=desc, utr=utr, platform=alt_plat)

    grp_id = f"DUP{orig['transaction_id']}"
    orig["_is_duplicate"]  = True
    orig["_dup_group_id"]  = grp_id
    orig["_category"]      = merch["category"]
    dup["_is_duplicate"]   = True
    dup["_dup_group_id"]   = grp_id
    dup["_category"]       = merch["category"]
    dup["_orig_txn_id"]    = orig["transaction_id"]
    return [orig, dup], dup_type

def gen_anomaly(customer):
    """Generate one anomalous transaction."""
    atype = random.choice([
        "large_amount","unusual_time","rapid_repeat","spending_spike",
        "unusual_refund_sequence","inconsistent_direction"
    ])
    pool  = random.choice(list(MERCHANT_BY_CAT.values()))
    merch = random.choice(pool) if pool else MERCHANT_UNIVERSE[0]

    if atype == "large_amount":
        multiplier = random.uniform(5, 20)
        amt = round(merch["avg_amount"] * multiplier, 2)
    elif atype == "unusual_time":
        amt = amount_for_merchant(merch)
    else:
        amt = amount_for_merchant(merch)

    row = build_row(customer, merch, txn_type="DEBIT", amount=amt)
    # Override timestamp for night transactions
    if atype == "unusual_time":
        dt = datetime.fromisoformat(row["timestamp"])
        dt = dt.replace(hour=random.choice([0,1,2,23]), minute=random.randint(0,59))
        row["timestamp"] = dt.strftime("%Y-%m-%dT%H:%M:%S+05:30")

    row["_is_anomalous"]  = True
    row["_anomaly_type"]  = atype
    row["_category"]      = merch["category"]
    row["_difficulty"]    = "HARD"
    return row

def gen_split_payment(customer):
    """One group bill split into 2–3 person shares."""
    rows  = []
    cat   = random.choice(["Food","Travel","Entertainment"])
    pool  = MERCHANT_BY_CAT.get(cat,[])
    merch = random.choice(pool) if pool else MERCHANT_UNIVERSE[0]
    n_split = random.randint(2,4)
    total_bill = amount_for_merchant(merch) * n_split
    shares = []
    remaining = total_bill
    for i in range(n_split - 1):
        s = round(remaining / (n_split - i) * random.uniform(0.85,1.15), 2)
        s = min(s, remaining - 0.01)
        shares.append(s)
        remaining = round(remaining - s, 2)
    shares.append(round(remaining, 2))
    random.shuffle(shares)
    grp_id = f"SPLIT_{next_txn_id()}"
    ts = random_timestamp()
    for sh in shares:
        r = build_row(customer, merch, txn_type="DEBIT", timestamp=ts, amount=sh)
        r["_is_split"]   = True
        r["_dup_group_id"] = grp_id   # reuse field for split group
        r["_category"]   = cat
        rows.append(r)
    return rows, grp_id

def gen_noisy(customer):
    """Transactions with realistic missing / noisy fields."""
    pool  = random.choice(list(MERCHANT_BY_CAT.values()))
    merch = random.choice(pool) if pool else MERCHANT_UNIVERSE[0]
    noise_type = random.choice([
        "missing_name","missing_upi","missing_utr","missing_desc",
        "generic_desc","hinglish_desc","truncated_desc","whitespace_artifact"
    ])
    row = build_row(customer, merch, txn_type="DEBIT",
                    missing_name_prob=0.0, missing_upi_prob=0.0,
                    missing_utr_prob=0.0, missing_desc_prob=0.0)
    row["_category"]  = merch["category"]
    row["_difficulty"] = "MEDIUM"

    if noise_type == "missing_name"      : row["name"]        = None
    if noise_type == "missing_upi"       : row["upi_id"]      = None
    if noise_type == "missing_utr"       : row["utr_no"]      = None
    if noise_type == "missing_desc"      : row["description"] = None
    if noise_type == "generic_desc"      : row["description"] = generic_description()
    if noise_type == "hinglish_desc"     : row["description"] = random.choice(HINGLISH)
    if noise_type == "truncated_desc"    :
        d = row["description"] or "UPI PAYMENT"
        row["description"] = d[:max(4,random.randint(5,15))]
    if noise_type == "whitespace_artifact":
        row["name"]   = row.get("name") and "   " + row["name"] + "   "
        row["source_label"] = random.choice([None,"N/A","-","NA",""])
    return row

def gen_atm(customer):
    """ATM cash withdrawal."""
    atm_merchants = MERCHANT_BY_CAT.get("Cash Withdrawal",[])
    if not atm_merchants:
        atm_merchants = [{"merchant_id":"ATM0","canonical":"ATM","aliases":["ATM"],
                         "category":"Cash Withdrawal","subcategory":"ATM Withdrawal",
                         "upi_suffix":"","avg_amount":3000,"std_amount":2000}]
    merch = random.choice(atm_merchants)
    amt   = random.choice([500,1000,2000,3000,5000,10000,
                           *[round(random.uniform(1000,8000),-2)]])
    row   = build_row(customer, merch, txn_type="DEBIT", amount=amt, is_atm=True)
    row["_category"] = "Cash Withdrawal"
    return row

# ─────────────────────────────────────────────
# 9.  MAIN GENERATION LOOP
# ─────────────────────────────────────────────

def generate_all(target=TARGET_ROWS):
    all_rows        = []
    refund_rels     = []
    dup_rels        = []

    # Distribution targets
    n_recurring     = int(target * 0.18)
    n_refund        = int(target * 0.04)
    n_reversal      = int(target * 0.01)
    n_duplicate     = int(target * 0.02)
    n_anomaly       = int(target * 0.03)
    n_noisy         = int(target * 0.07)
    n_split         = int(target * 0.02)
    n_atm           = int(target * 0.02)
    n_ordinary      = target - (n_recurring + n_refund + n_reversal +
                                n_duplicate + n_anomaly + n_noisy +
                                n_split + n_atm)

    print(f"[INFO] Target breakdown:")
    print(f"  Ordinary  : {n_ordinary}")
    print(f"  Recurring : {n_recurring}")
    print(f"  Refunds   : {n_refund}")
    print(f"  Reversals : {n_reversal}")
    print(f"  Duplicates: {n_duplicate}")
    print(f"  Anomalies : {n_anomaly}")
    print(f"  Noisy     : {n_noisy}")
    print(f"  Split Pay : {n_split}")
    print(f"  ATM       : {n_atm}")

    cust_idx = 0
    def next_cust():
        nonlocal cust_idx
        c = CUSTOMERS[cust_idx % len(CUSTOMERS)]
        cust_idx += 1
        return c

    # --- Ordinary ---
    print("[GEN] Ordinary transactions...")
    for _ in range(0, n_ordinary, 5):
        c = next_cust()
        rows = gen_ordinary(c, n=min(5, n_ordinary - len(all_rows)))
        all_rows.extend(rows)
        if len(all_rows) >= n_ordinary: break

    # --- Recurring ---
    print("[GEN] Recurring transactions...")
    rec_count = 0
    while rec_count < n_recurring:
        c = next_cust()
        rows = gen_recurring(c)
        all_rows.extend(rows)
        rec_count += len(rows)

    # --- Refunds ---
    print("[GEN] Refund pairs...")
    ref_count = 0
    while ref_count < n_refund:
        c = next_cust()
        pairs = gen_refund_pair(c)
        orig  = pairs[0]
        for ref_row in pairs[1:]:
            refund_rels.append({
                "original_transaction_id" : orig["transaction_id"],
                "refund_transaction_id"   : ref_row["transaction_id"],
                "original_amount"         : orig["amount"],
                "refund_amount"           : ref_row["amount"],
                "refund_type"             : "full" if ref_row["amount"]==orig["amount"] else "partial",
                "relationship_status"     : "linked",
                "is_orphan"               : False,
            })
        all_rows.extend(pairs)
        ref_count += len(pairs)

    # Orphan refunds (no original)
    for _ in range(max(5, n_refund // 10)):
        c = next_cust()
        pool  = random.choice(list(MERCHANT_BY_CAT.values()))
        merch = random.choice(pool) if pool else MERCHANT_UNIVERSE[0]
        r = build_row(c, merch, txn_type="CREDIT", is_refund=True,
                      orig_alias=pick_alias(merch))
        r["_is_refund"] = True
        r["_category"]  = merch["category"]
        r["_difficulty"] = "HARD"
        all_rows.append(r)
        refund_rels.append({
            "original_transaction_id" : None,
            "refund_transaction_id"   : r["transaction_id"],
            "original_amount"         : None,
            "refund_amount"           : r["amount"],
            "refund_type"             : "orphan",
            "relationship_status"     : "orphan",
            "is_orphan"               : True,
        })

    # --- Reversals ---
    print("[GEN] Reversals...")
    rev_count = 0
    while rev_count < n_reversal:
        c    = next_cust()
        pair = gen_reversal(c)
        all_rows.extend(pair)
        rev_count += len(pair)

    # --- Duplicates ---
    print("[GEN] Duplicates...")
    dup_count = 0
    while dup_count < n_duplicate:
        c          = next_cust()
        pair, dtype = gen_duplicate(c)
        orig, dup   = pair[0], pair[1]
        dup_rels.append({
            "dup_group_id"             : orig["_dup_group_id"],
            "original_transaction_id"  : orig["transaction_id"],
            "duplicate_transaction_id" : dup["transaction_id"],
            "duplicate_type"           : dtype,
            "confidence"               : 1.0,
        })
        all_rows.extend(pair)
        dup_count += len(pair)

    # Also add legitimate repeated transactions (NOT duplicates)
    print("[GEN] Legitimate repeated (non-duplicate) transactions...")
    for _ in range(n_duplicate // 2):
        c = next_cust()
        pool  = MERCHANT_BY_CAT.get("Utilities",[]) + MERCHANT_BY_CAT.get("Entertainment",[])
        merch = random.choice(pool) if pool else MERCHANT_UNIVERSE[0]
        for _ in range(random.randint(2,4)):
            r = build_row(c, merch, txn_type="DEBIT")
            r["_is_duplicate"] = False
            r["_is_recurring"] = True
            r["_category"]     = merch["category"]
            all_rows.append(r)

    # --- Anomalies ---
    print("[GEN] Anomalies...")
    for _ in range(n_anomaly):
        c = next_cust()
        all_rows.append(gen_anomaly(c))

    # --- Noisy ---
    print("[GEN] Noisy/incomplete transactions...")
    for _ in range(n_noisy):
        c = next_cust()
        all_rows.append(gen_noisy(c))

    # --- Split payments ---
    print("[GEN] Split payments...")
    sp_count = 0
    while sp_count < n_split:
        c = next_cust()
        splits, grp = gen_split_payment(c)
        all_rows.extend(splits)
        sp_count += len(splits)

    # --- ATM ---
    print("[GEN] ATM withdrawals...")
    for _ in range(n_atm):
        c = next_cust()
        all_rows.append(gen_atm(c))

    print(f"[INFO] Total rows generated: {len(all_rows)}")
    return all_rows, refund_rels, dup_rels

# ─────────────────────────────────────────────
# 10.  EXPORT HELPERS
# ─────────────────────────────────────────────
CANONICAL_COLS = [
    "transaction_id","timestamp","name","upi_id","utr_no",
    "type","amount","source_label","description","source_platform"
]
ANNOTATION_COLS = [
    "transaction_id","true_category","true_subcategory","merchant_normalized",
    "transaction_purpose","is_refund","is_reversal","is_duplicate","is_split_payment",
    "is_recurring","is_anomalous","anomaly_type","original_transaction_id",
    "related_transaction_id","label_confidence","label_evidence","difficulty_level",
    "split_group_id"
]

def to_canonical(rows):
    out = []
    for r in rows:
        out.append({c: r.get(c) for c in CANONICAL_COLS})
    return out

def to_annotations(rows):
    out = []
    for r in rows:
        merch = MERCHANT_BY_ID.get(r.get("_merchant_id",""), {})
        out.append({
            "transaction_id"         : r["transaction_id"],
            "true_category"          : r.get("_category","Other / Unknown"),
            "true_subcategory"       : r.get("_subcategory") or merch.get("subcategory"),
            "merchant_normalized"    : merch.get("canonical"),
            "transaction_purpose"    : "REFUND" if r.get("_is_refund") else
                                       "REVERSAL" if r.get("_is_reversal") else
                                       "PURCHASE",
            "is_refund"              : r.get("_is_refund",False),
            "is_reversal"            : r.get("_is_reversal",False),
            "is_duplicate"           : r.get("_is_duplicate",False),
            "is_split_payment"       : r.get("_is_split",False),
            "is_recurring"           : r.get("_is_recurring",False),
            "is_anomalous"           : r.get("_is_anomalous",False),
            "anomaly_type"           : r.get("_anomaly_type"),
            "original_transaction_id": r.get("_orig_txn_id"),
            "related_transaction_id" : r.get("_orig_txn_id"),
            "label_confidence"       : 1.0 if r.get("_difficulty","EASY")=="EASY" else
                                       0.85 if r.get("_difficulty")=="MEDIUM" else 0.70,
            "label_evidence"         : "synthetic_generation",
            "difficulty_level"       : r.get("_difficulty","EASY"),
            "split_group_id"         : r.get("_dup_group_id") if r.get("_is_split") else None,
        })
    return out

def save_csv(rows, path, cols=None):
    if not rows: return
    keys = cols or list(rows[0].keys())
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=keys, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
    print(f"  Saved {len(rows):,} rows → {path}")

# ─────────────────────────────────────────────
# 11.  TRAIN / VAL / TEST SPLIT
# ─────────────────────────────────────────────
def group_aware_split(rows, annotations, refund_rels, dup_rels):
    """Group-aware split: keep refund pairs and dup groups together."""
    ann_by_txn = {a["transaction_id"]: a for a in annotations}

    # Build groups
    groups = {}   # group_id → list of transaction_ids
    assigned = {}

    # Refund groups
    for rel in refund_rels:
        gid = f"REF_{rel.get('original_transaction_id','ORPHAN')}"
        if gid not in groups: groups[gid] = set()
        if rel.get("original_transaction_id"):
            groups[gid].add(rel["original_transaction_id"])
        groups[gid].add(rel["refund_transaction_id"])

    # Duplicate groups
    for rel in dup_rels:
        gid = rel["dup_group_id"]
        if gid not in groups: groups[gid] = set()
        groups[gid].add(rel["original_transaction_id"])
        groups[gid].add(rel["duplicate_transaction_id"])

    # Assign rows to groups or singletons
    txn_to_group = {}
    for gid, tids in groups.items():
        for tid in tids:
            txn_to_group[tid] = gid

    # Shuffle group IDs for reproducible split
    all_group_ids = list(groups.keys())
    singleton_txns = [r["transaction_id"] for r in rows if r["transaction_id"] not in txn_to_group]

    random.shuffle(all_group_ids)
    random.shuffle(singleton_txns)

    n_train_g = int(len(all_group_ids) * 0.70)
    n_val_g   = int(len(all_group_ids) * 0.15)
    train_groups = set(all_group_ids[:n_train_g])
    val_groups   = set(all_group_ids[n_train_g:n_train_g+n_val_g])
    test_groups  = set(all_group_ids[n_train_g+n_val_g:])

    n_train_s = int(len(singleton_txns) * 0.70)
    n_val_s   = int(len(singleton_txns) * 0.15)
    train_singletons = set(singleton_txns[:n_train_s])
    val_singletons   = set(singleton_txns[n_train_s:n_train_s+n_val_s])
    test_singletons  = set(singleton_txns[n_train_s+n_val_s:])

    def get_split(tid):
        gid = txn_to_group.get(tid)
        if gid:
            if gid in train_groups: return "train"
            if gid in val_groups:   return "val"
            return "test"
        if tid in train_singletons: return "train"
        if tid in val_singletons:   return "val"
        return "test"

    train_rows, val_rows, test_rows = [], [], []
    train_ann,  val_ann,  test_ann  = [], [], []

    for r in rows:
        sp = get_split(r["transaction_id"])
        if sp == "train":
            train_rows.append(r); train_ann.append(ann_by_txn.get(r["transaction_id"],{}))
        elif sp == "val":
            val_rows.append(r);   val_ann.append(ann_by_txn.get(r["transaction_id"],{}))
        else:
            test_rows.append(r);  test_ann.append(ann_by_txn.get(r["transaction_id"],{}))

    # Challenge set: HARD difficulty from test rows
    challenge_rows = [r for r in test_rows if r.get("_difficulty") in ("HARD","MEDIUM")]
    challenge_ann  = [ann_by_txn.get(r["transaction_id"],{}) for r in challenge_rows]

    print(f"  Train: {len(train_rows):,} | Val: {len(val_rows):,} | "
          f"Test: {len(test_rows):,} | Challenge: {len(challenge_rows):,}")
    return (train_rows, train_ann), (val_rows, val_ann), (test_rows, test_ann), \
           (challenge_rows, challenge_ann)

# ─────────────────────────────────────────────
# 12.  SOURCE-SPECIFIC RAW STATEMENT GENERATORS
# ─────────────────────────────────────────────

def gen_paytm_statement(rows, sample_n=500):
    """Paytm-style CSV with their column conventions."""
    sample = random.sample([r for r in rows if r["source_platform"]=="Paytm"],
                           min(sample_n, len([r for r in rows if r["source_platform"]=="Paytm"])))
    out = []
    for r in sample:
        ts = datetime.fromisoformat(r["timestamp"])
        out.append({
            "Transaction Date"   : ts.strftime("%d %b %Y"),
            "Transaction Time"   : ts.strftime("%I:%M %p"),
            "Amount (INR)"       : r["amount"],
            "Type"               : "Paid" if r["type"]=="DEBIT" else "Received",
            "Transaction Details": r["description"] or "",
            "Notes"              : r["source_label"] or "",
            "Transaction ID"     : r["utr_no"] or "",
            "Merchant/Payee"     : r["name"] or "",
        })
    return out

def gen_phonepe_statement(rows, sample_n=500):
    """PhonePe-style CSV."""
    sample = random.sample([r for r in rows if r["source_platform"]=="PhonePe"],
                           min(sample_n, len([r for r in rows if r["source_platform"]=="PhonePe"])))
    out = []
    for r in sample:
        ts = datetime.fromisoformat(r["timestamp"])
        out.append({
            "Date"              : ts.strftime("%Y-%m-%d %H:%M:%S"),
            "Transaction Type"  : "Debit" if r["type"]=="DEBIT" else "Credit",
            "Amount"            : r["amount"],
            "Recipient/Sender"  : r["name"] or "",
            "UPI Transaction ID": r["upi_id"] or "",
            "UTR No."           : r["utr_no"] or "",
            "Remarks"           : r["description"] or "",
            "Status"            : "SUCCESS",
            "Category"          : r["source_label"] or "",
        })
    return out

def gen_canara_statement(rows, sample_n=500):
    """Canara Bank-style passbook CSV."""
    sample = random.sample([r for r in rows if r["source_platform"]=="Canara Bank"],
                           min(sample_n, len([r for r in rows if r["source_platform"]=="Canara Bank"])))
    balance = round(random.uniform(10000, 100000), 2)
    out = []
    for r in sample:
        ts = datetime.fromisoformat(r["timestamp"])
        dr = r["amount"] if r["type"]=="DEBIT" else ""
        cr = r["amount"] if r["type"]=="CREDIT" else ""
        balance = round(balance - r["amount"] if r["type"]=="DEBIT" else balance + r["amount"], 2)
        out.append({
            "Date"       : ts.strftime("%d/%m/%Y"),
            "Particulars": r["description"] or "",
            "Chq/Ref.No.": r["utr_no"] or "",
            "Debit"      : dr,
            "Credit"     : cr,
            "Balance"    : balance,
        })
    return out

def gen_unionbank_statement(rows, sample_n=500):
    """Union Bank of India-style CSV."""
    sample = random.sample([r for r in rows if r["source_platform"]=="Union Bank"],
                           min(sample_n, len([r for r in rows if r["source_platform"]=="Union Bank"])))
    balance = round(random.uniform(5000, 80000), 2)
    out = []
    for r in sample:
        ts = datetime.fromisoformat(r["timestamp"])
        balance = round(balance - r["amount"] if r["type"]=="DEBIT" else balance + r["amount"], 2)
        out.append({
            "Txn Date"  : ts.strftime("%d-%m-%Y"),
            "Txn ID"    : r["utr_no"] or "",
            "Remarks"   : r["description"] or "",
            "Cr/Dr"     : "Dr" if r["type"]=="DEBIT" else "Cr",
            "Amount"    : r["amount"],
            "Balance"   : f"{balance:.2f}",
        })
    return out

# ─────────────────────────────────────────────
# 13.  DATA QUALITY REPORT
# ─────────────────────────────────────────────

def quality_report(all_rows, canonical, annotations,
                   train_rows, val_rows, test_rows, challenge_rows,
                   refund_rels, dup_rels):
    df  = pd.DataFrame(canonical)
    ann = pd.DataFrame(annotations)

    print("\n[QUALITY REPORT]")
    print(f"  Total rows           : {len(df):,}")
    print(f"  Unique transaction_id: {df['transaction_id'].nunique():,}")
    assert df['transaction_id'].nunique() == len(df), "FAIL: Duplicate transaction_ids!"
    assert df['amount'].gt(0).all(), "FAIL: Non-positive amounts!"
    assert df['type'].isin(['CREDIT','DEBIT']).all(), "FAIL: Invalid type values!"
    print("  [PASS] Unique IDs, positive amounts, valid types")

    missing = df.isnull().mean().round(3) * 100
    print(f"\n  Missing value rates (%):")
    for col in CANONICAL_COLS:
        print(f"    {col:<20}: {missing.get(col,0):.1f}%")

    cat_dist = ann['true_category'].value_counts()
    print(f"\n  Category distribution (top 10):")
    for cat, cnt in cat_dist.head(10).items():
        print(f"    {cat:<30}: {cnt:,} ({100*cnt/len(ann):.1f}%)")

    print(f"\n  Refund records       : {ann['is_refund'].sum():,}")
    print(f"  Reversal records     : {ann['is_reversal'].sum():,}")
    print(f"  Duplicate records    : {ann['is_duplicate'].sum():,}")
    print(f"  Anomalous records    : {ann['is_anomalous'].sum():,}")
    print(f"  Recurring records    : {ann['is_recurring'].sum():,}")
    print(f"  Split payments       : {ann['is_split_payment'].sum():,}")
    print(f"\n  Train split          : {len(train_rows):,}")
    print(f"  Val split            : {len(val_rows):,}")
    print(f"  Test split           : {len(test_rows):,}")
    print(f"  Challenge split      : {len(challenge_rows):,}")

    # Check no category in canonical
    assert "true_category" not in df.columns, "FAIL: true_category found in canonical!"
    print("  [PASS] No true_category leakage in canonical CSV")

    report_rows = []
    report_rows.append({"metric":"total_rows","value":len(df)})
    report_rows.append({"metric":"unique_transaction_ids","value":df['transaction_id'].nunique()})
    report_rows.append({"metric":"train_rows","value":len(train_rows)})
    report_rows.append({"metric":"val_rows","value":len(val_rows)})
    report_rows.append({"metric":"test_rows","value":len(test_rows)})
    report_rows.append({"metric":"challenge_rows","value":len(challenge_rows)})
    report_rows.append({"metric":"refund_relationships","value":len(refund_rels)})
    report_rows.append({"metric":"duplicate_relationships","value":len(dup_rels)})
    for col in CANONICAL_COLS:
        report_rows.append({"metric":f"missing_pct_{col}","value":round(missing.get(col,0),2)})
    for cat, cnt in cat_dist.items():
        report_rows.append({"metric":f"cat_{cat.replace(' ','_')}","value":int(cnt)})
    return report_rows

# ─────────────────────────────────────────────
# 14.  CATEGORY DICTIONARY (xlsx)
# ─────────────────────────────────────────────

def write_category_dict(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Category Dictionary"
    headers = ["Category","Subcategory","Definition","Inclusion Rules","Exclusion Rules","Examples"]
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    for ci, h in enumerate(headers, 1):
        cell = ws.cell(1, ci, h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 25
    ws.column_dimensions["C"].width = 40
    ws.column_dimensions["D"].width = 40
    ws.column_dimensions["E"].width = 40
    ws.column_dimensions["F"].width = 40

    row_idx = 2
    for cat, info in TAXONOMY.items():
        for sub in info["subcategories"]:
            ws.cell(row_idx, 1, cat)
            ws.cell(row_idx, 2, sub)
            ws.cell(row_idx, 3, f"Transactions belonging to {cat} > {sub}")
            ws.cell(row_idx, 4, info["inclusion"])
            ws.cell(row_idx, 5, info["exclusion"])
            ws.cell(row_idx, 6, "; ".join(info.get("examples",[])))
            row_idx += 1
    wb.save(path)
    print(f"  Saved category dictionary → {path}")

# ─────────────────────────────────────────────
# 15.  SOURCE MAPPING (csv)
# ─────────────────────────────────────────────

def write_source_mapping(path):
    rows = [
        # Paytm
        {"source":"Paytm","source_column":"Transaction Date","canonical_field":"timestamp","parsing_notes":"Parse as '%d %b %Y', combine with Transaction Time"},
        {"source":"Paytm","source_column":"Transaction Time","canonical_field":"timestamp","parsing_notes":"Combine with Transaction Date"},
        {"source":"Paytm","source_column":"Amount (INR)","canonical_field":"amount","parsing_notes":"Numeric; remove commas if present"},
        {"source":"Paytm","source_column":"Type","canonical_field":"type","parsing_notes":"'Paid' → DEBIT; 'Received' → CREDIT"},
        {"source":"Paytm","source_column":"Transaction Details","canonical_field":"description","parsing_notes":"Raw narration; preserve as-is"},
        {"source":"Paytm","source_column":"Notes","canonical_field":"source_label","parsing_notes":"May be empty"},
        {"source":"Paytm","source_column":"Transaction ID","canonical_field":"utr_no","parsing_notes":"May be empty"},
        {"source":"Paytm","source_column":"Merchant/Payee","canonical_field":"name","parsing_notes":"May be empty"},
        # PhonePe
        {"source":"PhonePe","source_column":"Date","canonical_field":"timestamp","parsing_notes":"Parse as '%Y-%m-%d %H:%M:%S'"},
        {"source":"PhonePe","source_column":"Transaction Type","canonical_field":"type","parsing_notes":"'Debit' → DEBIT; 'Credit' → CREDIT"},
        {"source":"PhonePe","source_column":"Amount","canonical_field":"amount","parsing_notes":"Numeric"},
        {"source":"PhonePe","source_column":"Recipient/Sender","canonical_field":"name","parsing_notes":"Counterparty name"},
        {"source":"PhonePe","source_column":"UPI Transaction ID","canonical_field":"upi_id","parsing_notes":"UPI VPA / ID"},
        {"source":"PhonePe","source_column":"UTR No.","canonical_field":"utr_no","parsing_notes":"Bank reference"},
        {"source":"PhonePe","source_column":"Remarks","canonical_field":"description","parsing_notes":"Transaction narration"},
        {"source":"PhonePe","source_column":"Category","canonical_field":"source_label","parsing_notes":"PhonePe's own category tag"},
        # Canara Bank
        {"source":"Canara Bank","source_column":"Date","canonical_field":"timestamp","parsing_notes":"Parse as '%d/%m/%Y'; no time available"},
        {"source":"Canara Bank","source_column":"Particulars","canonical_field":"description","parsing_notes":"Bank narration"},
        {"source":"Canara Bank","source_column":"Chq/Ref.No.","canonical_field":"utr_no","parsing_notes":"Cheque or reference number"},
        {"source":"Canara Bank","source_column":"Debit","canonical_field":"amount + type=DEBIT","parsing_notes":"If non-empty, set type=DEBIT"},
        {"source":"Canara Bank","source_column":"Credit","canonical_field":"amount + type=CREDIT","parsing_notes":"If non-empty, set type=CREDIT"},
        {"source":"Canara Bank","source_column":"Balance","canonical_field":"N/A (source-specific)","parsing_notes":"Balance column; not in canonical schema"},
        # Union Bank
        {"source":"Union Bank","source_column":"Txn Date","canonical_field":"timestamp","parsing_notes":"Parse as '%d-%m-%Y'; no time"},
        {"source":"Union Bank","source_column":"Txn ID","canonical_field":"utr_no","parsing_notes":"Transaction reference"},
        {"source":"Union Bank","source_column":"Remarks","canonical_field":"description","parsing_notes":"Narration"},
        {"source":"Union Bank","source_column":"Cr/Dr","canonical_field":"type","parsing_notes":"'Dr' → DEBIT; 'Cr' → CREDIT"},
        {"source":"Union Bank","source_column":"Amount","canonical_field":"amount","parsing_notes":"Numeric; may contain commas"},
        {"source":"Union Bank","source_column":"Balance","canonical_field":"N/A (source-specific)","parsing_notes":"Balance column"},
    ]
    save_csv(rows, path)

# ─────────────────────────────────────────────
# 16.  CUSTOMER CONTEXT
# ─────────────────────────────────────────────

def write_customer_context(path):
    rows = []
    for c in CUSTOMERS:
        rows.append({
            "customer_id"      : c["customer_id"],
            "city"             : c["city"],
            "primary_platform" : c["primary_platform"],
            "monthly_income"   : c["monthly_income"],
            "is_tenant"        : c["tenant"],
            "has_vehicle"      : c["has_vehicle"],
            "has_kids"         : c["has_kids"],
            "is_freelancer"    : c["freelancer"],
            "is_investor"      : c["investor"],
        })
    save_csv(rows, path)

# ─────────────────────────────────────────────
# 17.  README
# ─────────────────────────────────────────────
README = """# SpendSmart Synthetic Transaction Dataset

## Overview
A synthetic dataset for training and evaluating SpendSmart's transaction intelligence system.
Covers ~50,000 transactions across four Indian payment sources: Paytm, PhonePe, Canara Bank, Union Bank.

## Quick Start

### Install dependencies
```
pip install pandas openpyxl faker
```

### Run the generator
```
python generate_dataset.py --rows 50000 --seed 42 --out ./output
```

### Load canonical data
```python
import pandas as pd
df = pd.read_csv("output/canonical_transactions.csv")
print(df.shape, df.dtypes)
```

### Load into SQLite
```python
import sqlite3, pandas as pd
conn = sqlite3.connect("spendsmart.db")
df = pd.read_csv("output/canonical_transactions.csv")
df.to_sql("transactions", conn, if_exists="replace", index=False)
```

### Load training labels
```python
ann = pd.read_csv("output/training_annotations.csv")
train = pd.read_csv("output/train.csv")
# Merge for training
merged = train.merge(ann[['transaction_id','true_category']], on='transaction_id')
X = merged.drop(columns=['true_category'])
y = merged['true_category']
```

## Files

| File | Description |
|------|-------------|
| canonical_transactions.csv | Production schema; no labels |
| training_annotations.csv | Ground-truth labels and metadata |
| train.csv | 70% training split |
| validation.csv | 15% validation split |
| test.csv | 15% test split |
| challenge_test.csv | Hard/noisy/missing cases |
| refund_relationships.csv | Refund ↔ original links |
| duplicate_relationships.csv | Duplicate group mappings |
| customer_context.csv | Synthetic customer profiles |
| category_dictionary.xlsx | Full taxonomy with rules |
| source_statement_samples/ | Raw platform-specific CSVs |
| source_mapping.csv | Column → canonical field map |
| data_quality_report.csv | Validation metrics |

## Avoiding Target Leakage
- `true_category` is ONLY in `training_annotations.csv`, never in canonical or raw files.
- Do NOT use `transaction_id`, `source_platform`, or `_merchant_id` as features.
- Recommended features: `amount`, `type`, `description` (TF-IDF/embed), `source_platform` (as category),
  `source_label`, `name` (when present), time-of-day, day-of-week.

## Train/Test Split Notes
- Split is group-aware: refund pairs and duplicate groups always land in the same split.
- Challenge set is a subset of the test split with difficulty=HARD or MEDIUM.
- For time-based evaluation, filter train/test by `timestamp` year.

## Limitations
- This is a SYNTHETIC dataset. Real-world performance must be validated on consented real data.
- Merchant universe (~550 entities) is fictional. Real deployment requires merchant normalization.
- Category ambiguity is partially simulated; real transactions will have more edge cases.
- Language diversity (Hinglish) is sampled; a real system should handle full regional variety.
"""

# ─────────────────────────────────────────────
# 18.  MAIN ENTRY POINT
# ─────────────────────────────────────────────

def main(target=TARGET_ROWS, out_dir="./output"):
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    (out / "source_statement_samples").mkdir(exist_ok=True)

    print(f"=== SpendSmart Dataset Generator  seed={SEED}  target={target:,} ===\n")

    # Stage 4–8: Generate transactions
    all_rows, refund_rels, dup_rels = generate_all(target)

    # Stage 9: Annotations
    print("[ANNOT] Building annotations...")
    canonical   = to_canonical(all_rows)
    annotations = to_annotations(all_rows)

    # Stage 10: Splits
    print("[SPLIT] Performing group-aware split...")
    (train_rows, train_ann), (val_rows, val_ann), (test_rows, test_ann), \
    (chal_rows, chal_ann) = group_aware_split(all_rows, annotations, refund_rels, dup_rels)

    # Stage 11: Quality
    print("[QC] Running quality checks...")
    qc_rows = quality_report(all_rows, canonical, annotations,
                             train_rows, val_rows, test_rows, chal_rows,
                             refund_rels, dup_rels)

    # Stage 12: Export
    print("\n[EXPORT] Writing files...")
    save_csv(canonical,   out/"canonical_transactions.csv",  CANONICAL_COLS)
    save_csv(annotations, out/"training_annotations.csv",    ANNOTATION_COLS)
    save_csv(to_canonical(train_rows), out/"train.csv",      CANONICAL_COLS)
    save_csv(to_canonical(val_rows),   out/"validation.csv", CANONICAL_COLS)
    save_csv(to_canonical(test_rows),  out/"test.csv",       CANONICAL_COLS)
    save_csv(to_canonical(chal_rows),  out/"challenge_test.csv", CANONICAL_COLS)
    save_csv(refund_rels, out/"refund_relationships.csv")
    save_csv(dup_rels,    out/"duplicate_relationships.csv")
    save_csv(qc_rows,     out/"data_quality_report.csv")
    write_customer_context(out/"customer_context.csv")
    write_source_mapping(out/"source_mapping.csv")
    write_category_dict(out/"category_dictionary.xlsx")

    # Source-specific statements
    ss_dir = out/"source_statement_samples"
    save_csv(gen_paytm_statement(all_rows),    ss_dir/"paytm_sample.csv")
    save_csv(gen_phonepe_statement(all_rows),  ss_dir/"phonepe_sample.csv")
    save_csv(gen_canara_statement(all_rows),   ss_dir/"canara_bank_sample.csv")
    save_csv(gen_unionbank_statement(all_rows),ss_dir/"union_bank_sample.csv")

    # README
    (out/"README.md").write_text(README)
    print(f"  Saved README.md")

    print(f"\n=== GENERATION COMPLETE ===")
    print(f"  Output directory : {out.resolve()}")
    print(f"  Total rows       : {len(canonical):,}")
    return len(canonical)

# ─────────────────────────────────────────────
if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--rows",  type=int, default=TARGET_ROWS)
    parser.add_argument("--seed",  type=int, default=SEED)
    parser.add_argument("--out",   type=str, default="./output")
    args = parser.parse_args()
    random.seed(args.seed)
    main(target=args.rows, out_dir=args.out)
