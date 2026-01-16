from flask import Flask, request, render_template
import pandas as pd
import csv
from datetime import datetime, timedelta
import random
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
from rapidfuzz import fuzz
from multiprocessing import Pool, cpu_count

app = Flask(__name__)

# File paths
original_file = "New Microsoft Excel Worksheet.csv"
processed_file = "legal_text_classification_with_advanced_priorities.csv"

# Keywords and priority mapping (copy from New Text Document.txt)
keywords = {
    "Criminal Case": {
        "Murder": [
            "homicide", "killing", "manslaughter", "assassination", "premeditated",
            "death", "crime of passion", "fatal", "intentional killing", "murder weapon",
            "execution", "negligent homicide", "first-degree", "second-degree", "reckless",
            "voluntary", "involuntary", "unlawful", "violent", "criminal intent",
            "motive", "perpetrator", "victim", "evidence", "witness",
            "trial", "autopsy", "forensic", "confession", "conviction",
            "acquittal", "prosecution", "defense", "testimony", "alibi",
            "bloodstain", "weapon", "scene", "suspicion", "poisoning",
            "strangulation", "stabbing", "shooting", "beating", "investigation",
            "crime scene", "postmortem", "premeditation", "criminal negligence", "lethal force"
        ],
        "Rape": [
            "sexual assault", "non-consensual", "abuse", "sexual violence", "coercion",
            "harassment", "victim", "assaulted", "misconduct", "perpetrator",
            "trauma", "rape shield", "allegation", "forensic", "medical",
            "testimony", "reporting", "DNA evidence", "penetration", "attack",
            "guilt", "statutory", "child", "exploitation", "offender",
            "survivor", "cross-examination", "law enforcement", "protection", "rehabilitation",
            "justice", "offense", "victim-blaming", "stigma", "investigation",
            "sexual predator", "crime", "punishment", "consent", "emotional distress",
            "verbal assault", "witness", "legal", "assault report", "prosecutor",
            "psychological impact", "physical harm", "medical report", "testimony consistency", "rape kit"
        ],
        "Kidnapping": [
            "abduction", "hostage", "ransom", "unlawful detention", "illegal confinement",
            "rescue", "demand", "kidnapper", "victim", "coercion",
            "threat", "capture", "detain", "missing", "criminal intent",
            "negotiation", "escape", "parental", "child", "trafficking",
            "held", "disappearance", "location", "surveillance", "tracking",
            "incident", "suspect", "family", "police", "emergency",
            "investigation", "case", "evidence", "witness", "testimony",
            "law enforcement", "custody", "penalty", "protection", "court",
            "arrest", "crime prevention", "child protection", "legal action", "trial",
            "rescue operation", "criminal mastermind", "threat letter", "negotiator", "safe house"
        ],
        "Theft": [
            "burglary", "robbery", "larceny", "stealing", "fraud",
            "embezzlement", "unauthorized access", "break-in", "pickpocketing", "shoplifting",
            "identity theft", "forgery", "counterfeit", "looting", "theft ring",
            "trespassing", "criminal act", "damage", "loss", "report",
            "police", "investigation", "arrest", "suspect", "accomplice",
            "prosecution", "testimony", "witness", "evidence", "case",
            "defense", "trial", "conviction", "sentence", "penalty",
            "insurance", "compensation", "security", "surveillance", "recovery",
            "legal", "court", "custody", "rehabilitation", "prevention",
            "cyber theft", "financial fraud", "stolen goods", "lock picking", "alarm system"
        ]
    },
    "Civil Case": {
        "Property Dispute": [
            "real estate", "ownership", "boundary", "title", "deed",
            "landlord", "tenant", "land use", "contract", "dispute resolution",
            "eviction", "lease", "property rights", "inheritance", "damages",
            " court", "judgment", "land", "possession", "sublease",
            "zoning", "encroachment", "lawsuit", "mortgage", "foreclosure"
        ],
        "Breach of Contract": [
            "agreement", "contract", "terms", "party", "obligation",
            "liability", "remedies", "breach", "enforceable", "negotiation",
            "default", "performance", "dispute", "legal action", "damages",
            "compensation", "terms violation", "failure", "contractual", "settlement",
            "indemnity", "penalty", "arbitration", "mediation", "resolution"
        ]
    },
    "Family Law Case": {
        "Divorce": [
            "separation", "marriage", "dissolution", "custody", "alimony",
            "child support", "property division", "spousal support", "annulment", "infidelity",
            "mediation", "court order", "filing", "child custody", "agreement",
            "legal separation", "marital settlement", "witness", "testimony", "parenting plan"
        ]
    },
    "Corporate Law Case": {
        "Insider Trading": [
            "stock market", "securities", "fraud", "confidential", "material information",
            "shareholder", "stockbroker", "investor", "violation", "penalty",
            "profit", "insider", "disclosure", "illegal", "scandal",
            "fines", "investigation", "market manipulation", "commission", "lawsuit"
        ]
    },
    "Intellectual Property Law": {
        "Patent Infringement": [
            "invention", "patent", "rights", "owner", "claim",
            "unauthorized use", "technology", "design", "product", "copying",
            "counterfeit", "legal action", "patent holder", "defense", "court case",
            "violation", "prosecution", "defendant", "claimant", "settlement"
        ]
    },
    "Consumer Protection Law": {
        "Product Liability": [
            "product defect", "consumer rights", "manufacturer", "damage", "personal injury",
            "liability", "safety", "fault", "warranty", "design defect",
            "defective product", "class action", "damages", "consumer protection",
            "recall", "medical device", "defective design", "court case", "lawsuit"
        ],
        "Fraudulent Practices": [
            "fraud", "deception", "misrepresentation", "scam", "illegal",
            "false advertising", "consumer rights", "criminal intent", "court ruling",
            "embezzlement", "misleading", "deceit", "legal action", "court decision",
            "damages", "investigation", "witness", "financial fraud"
        ],
        "False Advertising": [
            "misleading", "advertising", "false claims", "untruthful", "deceptive marketing",
            "consumer protection", "advertisement", "product misrepresentation", "liability",
            "claims", "court case", "lawsuit", "damages", "marketing practices",
            "unfair trade", "disclosure", "consumer rights", "court decision"
        ],
        "Unfair Trade Practices": [
            "deceptive trade", "market manipulation", "antitrust", "monopoly", "exploitation",
            "anti-competitive", "false claims", "consumer rights", "fraud",
            "business ethics", "unfair practices", "monopolistic", "court ruling",
            "restraint of trade", "market domination", "price-fixing", "investigation"
        ]
    },
    "Environmental Law": {
        "Climate Change Litigation": [
            "global warming", "climate change", "carbon emissions", "environmental protection",
            "environmental law", "litigation", "lawsuit", "fossil fuels", "deforestation",
            "court case", "mitigation", "renewable energy", "greenhouse gases", "policy",
            "climate action", "global emissions", "ecosystem", "sustainability"
        ],
        "Pollution": [
            "pollution", "toxic waste", "environmental harm", "air quality", "water pollution",
            "landfill", "contamination", "industrial waste", "illegal dumping", "cleanup",
            "lawsuit", "environmental protection", "court case", "penalty", "hazardous",
            "damage", "public health", " pollutants", "emissions", "regulation"
        ],
        "Wildlife Protection": [
            "wildlife", "endangered species", "conservation", "habitat", "poaching",
            "illegal hunting", "extinction", "biodiversity", "sustainable", "environmental",
            "lawsuit", "deforestation", "protected species", "ecosystem", "laws",
            "protection act", "sanctuary", "zoning", "court ruling"
        ]
    },
    "Taxation Law": {
        "Tax Evasion": [
            "tax fraud", "income concealment", "false return", "illegal deductions",
            "offshore accounts", "audit", "IRS investigation", "penalty", "fraudulent practices",
            "concealment of income", "undisclosed assets", "unreported earnings", "tax avoidance",
            "taxpayer", "false documentation", "fines", "financial misreporting", "court case",
            "government investigation", "illegal tax shelters", "non-compliance"
        ],
        "Tax Fraud": [
            "fraudulent returns", "false information", "misrepresentation", "illegal deductions",
            "income misreporting", "concealment", "audit", "government investigation", "penalties",
            "court case", "taxpayer fraud", "false documentation", "intentional misstatement",
            "illegal tax shelters", "evading taxes", "financial misreporting", "forgery", "criminal tax fraud"
        ],
        "GST Non-Compliance": [
            "GST fraud", "non-payment", "underreporting", "GST evasion", "GST avoidance",
            "GST return", "business audit", "unpaid taxes", "false claims", "tax misreporting",
            "undisclosed income", "audit", "penalty", "GST invoice manipulation", "court case",
            "government investigation", "non-compliance penalty"
        ],
        "Property Tax Dispute": [
            "property tax", "dispute", "assessment", "valuation", "unpaid taxes",
            "taxpayer", "appeal", "land value", "tax dispute resolution", "tax law",
            "appeal process", "tax assessment", "court hearing", "property owner", "valuation dispute",
            "property tax rate", "non-payment", "penalty", "tax assessment appeal"
        ]
    },
    "Employment Law": {
        "Workplace Harassment": [
            "sexual harassment", "bullying", "discrimination", "unwelcome behavior", "hostile work environment",
            "employee rights", "employer liability", "victim", "abuse", "workplace conduct",
            "harassment lawsuit", "court case", "complaint", "investigation", "retribution",
            "unfair treatment", "retaliation", "evidence", "settlement", "mediation", "reporting"
        ],
        "Wrongful Termination": [
            "unlawful dismissal", "termination without cause", "firing", "employee rights", "wrongful discharge",
            "retaliation", "constructive dismissal", "employment contract", "severance pay", "discrimination",
            "court case", "compensation", "damages", "wrongful discharge suit", "labor laws",
            "arbitration", "employment tribunal", "unfair dismissal", "termination agreement"
        ],
        "Discrimination at Workplace": [
            "equal employment opportunity", "workplace bias", "racial discrimination", "gender discrimination",
            "disability discrimination", "age discrimination", "sexual orientation", "affirmative action",
            "equal pay", "discriminatory practices", "court case", "unlawful treatment", "harassment",
            "employment law", "workplace rights", "compensation", "discriminatory practices",
            "remedies", "workplace investigation", "equal treatment", "reparations"
        ],
        "Wage Dispute": [
            "wages", "salary dispute", "overtime", "minimum wage", "payroll",
            "compensation", "underpayment", "employee rights", "unpaid wages", "court case",
            "employment contract", "wage claim", "back pay", "payment dispute", "labor law",
            "overtime compensation", "wage theft", "salary negotiation", "payment in arrears"
        ]
    },
    "Medical Malpractice": {
        "Wrongful Death": [
            "negligence", "medical negligence", "hospital liability", "wrongful death suit",
            "malpractice", "death due to errors", "patient care", "medical standard", "wrongful death claim",
            "court case", "compensation ", "damages", "hospitals", "nursing home", "healthcare liability",
            "post-mortem", "unnecessary procedure", "fatal error"
        ],
        "Negligence in Treatment": [
            "medical negligence", "incorrect diagnosis", "failure to treat", "misdiagnosis",
            "wrong medication", "treatment error", "hospital negligence", "healthcare provider",
            "failure to provide care", "doctor's liability", "treatment lawsuit", "evidence", "malpractice",
            "medical negligence claim", "injury", "failure to warn", "court case"
        ],
        "Misdiagnosis": [
            "wrong diagnosis", "medical error", "incorrect test results", "diagnostic error",
            "failure to diagnose", "misdiagnosis lawsuit", "incorrect treatment", "healthcare provider",
            "injury", "negligence", "doctor's error", "medical malpractice", "court case",
            "damages", "failure to provide proper care", "doctor's liability"
        ],
        "Surgical Error": [
            "surgical mistake", "operation error", "incorrect surgery", "negligent surgery",
            "surgical malpractice", "failure to follow procedure", "surgical injury", "hospital error",
            "wrong site surgery", "infection", "surgical negligence", "anesthesia error",
            "postoperative complications", "court case", "compensation", "patient harm",
            "surgical procedures"
        ]
    },
    "Cyber Law": {
        "Identity Theft": [
            "fraudulent activity", "personal information theft", "data breach", "credit card fraud",
            "social security fraud", "financial theft", "unauthorized use", "identity fraud",
            "online crime", "identity protection", "investigation", "court case", "criminal charge",
            "cybercrime", "stolen identity", "cybersecurity", "criminal intent"
        ],
        "Data Breach": [
            "data theft", "data leak", "cyberattack", "unauthorized access", "personal data",
            "cybersecurity breach", "private information", "hacking", "phishing", "identity theft",
            "company liability", "breach notification", "cybercrime", "court case", "data protection",
            "investigation", "compensation", "victim's rights", "class action lawsuit"
        ],
        "Cyberstalking": [
            "online harassment", "digital stalking", "online threats", "cyberbullying", "email harassment",
            "personal attack", "criminal activity", "investigation", "court case", "protection order",
            "harassment laws", "electronic surveillance", "social media harassment", "defamation"
        ],
        "Online Fraud": [
            "internet fraud", "online scam", "phishing", "cybercrime", "false advertising",
            "identity theft", "deceptive websites", "financial fraud", "online transaction fraud",
            "cyber fraud", "fraudulent scheme", "financial loss", "court case", "investigation",
            "data breach", "false claims", "unauthorized charge"
        ]
    },
    "Human Rights Law": {
        "Right to Life Violation": [
            "extrajudicial killing", "death penalty", "police brutality", "right to life", "state-sponsored violence",
            "torture", "unlawful killing", "death in custody", "human rights abuse", "unlawful execution",
            "violation of rights", "international law", "court case", "genocide", "war crimes"
        ],
        "Police Brutality": [
            "excessive force", "police violence", "law enforcement misconduct", "civil rights",
            "unlawful arrest", "brutality", "investigation", "wrongful death", "unlawful detainment",
            "taser misuse", "police reform", "court case", "prosecution", "abuse of power"
        ],
        "Refugee Rights Violation": [
            "refugee protection", "forced migration", "asylum seeker", "displacement", "human trafficking",
            "violence against refugees", "illegal detention", "international refugee law", "UNHCR",
            "violations of international law", "court case", "human rights abuse", "persecution",
            "refugee camps", "refugee status"
        ],
        "Freedom of Speech Violation": [
            "censorship", "freedom of expression", "hate speech", "freedom of press",
            "journalistic freedom", "political repression", "censorship laws", "court ruling",
            "oppression", "political speech", "human rights", "state control", "legal action", "civil liberties"
        ]
    },
    "Immigration Law": {
        "Illegal Immigration": [
            "undocumented", "border crossing", "deportation", "illegal entry",
            "undocumented immigrant", "border patrol", "visa violation", "immigration law",
            "removal proceedings", "refugee status", "alien status", "immigration fraud",
            "criminal alien", "immigration detention", "overstay", "criminal charges",
            "court case", "work visa violation", "illegal stay", "asylum claim"
        ],
        "Asylum Application Dispute": [
            "asylum", "refugee status", "immigration judge", "hearing", "refugee law",
            "asylum seeker", "court ruling", "persecution", "asylum application", "denied asylum",
            "appeal", "immigration court", "human rights violation", "country of origin",
            "political asylum", "credible fear", "border security", "documentation",
            "asylum eligibility", "judicial review"
        ],
        "Deportation Appeal": [
            "deportation", "immigration appeal", "removal order", "appeal process",
            "court case", "alien deportation", "removal proceedings", "undocumented",
            "asylum seeker", "family petition", "stay of removal", "humanitarian appeal",
            "court ruling", "immigration judge", "lawful permanent resident", "citizenship",
            "order of removal", "ICE (Immigration and Customs Enforcement)"
        ],
        "Visa Fraud": [
            "fraudulent visa", "immigration fraud", "false documentation", "misrepresentation",
            "false claims", "unauthorized visa", "overstay", "illegal immigration",
            "consulate fraud", "fake visa", "tourist visa fraud", "employment visa fraud",
            "immigration law violation", "deportation", "court case", "fraudulent entry",
            "criminal charges", "border fraud"
        ]
    },
    "Bankruptcy Law": {
        "Fraudulent Bankruptcy": [
            "bankruptcy fraud", "fraudulent filing", "concealment of assets", "false declaration",
            "undisclosed property", "debtor fraud", "fraudulent transfer", "chapter 7 fraud",
            "bankruptcy trustee", "investigation", "court case", "false statement", "liquidation fraud",
            "personal bankruptcy fraud", "criminal charges", "bankruptcy petition", "debt restructuring"
        ],
        "Insolvency Filing": [
            "insolvency", "insolvency petition", "court filing", "bankruptcy petition",
            "liabilities", "creditor's claim", "liquidation", "insolvency practitioner",
            "debtor", "administration", "restructuring", "discharge of debts",
            "involuntary filing", "bankruptcy court", "reorganization", "court ruling",
            "financial distress"
        ],
        "Debt Restructuring": [
            "debt restructuring", "financial restructuring", "debt settlement", "loan modification",
            "creditor agreement", "reorganization plan", "bankruptcy court", "restructured debt",
            "court approval", "debtor relief", "debt consolidation", "negotiation", "financial advisor",
            "creditor committee", "out-of-court settlement", "forbearance agreement", "creditor relief"
        ],
        "Creditor Dispute": [
            "creditor", "dispute", "debt collection", "creditor's rights", "unpaid debt",
            "bankruptcy", "claim dispute", "court case", "disputed debt", "legal action",
            "debt settlement", "involuntary bankruptcy", "legal claim", "secured creditor",
            "unsecured creditor", "lien", "recovery"
        ]
    },
    "Personal Injury Law": {
        "Workplace Injury": [
            "workplace accident", "occupational injury", "employee injury", "workers' compensation",
            "safety violations", "slip and fall", "hazardous work conditions", "personal injury claim",
            "liability", "court case", "injury compensation", "workplace safety",
            "company liability", "medical treatment", "accident report", "employer negligence"
        ],
        "Product Liability Injury": [
            "product defect", "dangerous product", "manufacturing defect", "product recall",
            "product liability lawsuit", "consumer injury", "damaged goods", "product warning",
            "injury claim",
            "defective product", "legal liability", "consumer protection",
            "compensation", "court case", "design defect", "medical treatment",
            "consumer rights", "product recall notice"
        ],
        "Slip and Fall": [
            "slip and fall accident", "premises liability", "personal injury", "property owner",
            "unsafe condition", "accident report", "fall injury", "compensation claim",
            "court case", "negligence", "injury severity", "property maintenance",
            "hazardous condition", "medical treatment", "liability", "insurance claim"
        ],
        "Car Accident": [
            "auto accident", "vehicle collision", "road accident", "car crash", "vehicle damage",
            "personal injury", "insurance claim", "accident report", "traffic accident", "liability",
            "injury compensation", "negligence", "court case", "defensive driving", "driver fault",
            "road conditions", "emergency response", "witness", "hospital treatment"
        ]
    }
}

# Priority mapping
priority_mapping = {
    ("Criminal Case", "Murder"): 100,
    ("Criminal Case", "Rape"): 95,
    ("Criminal Case", "Kidnapping"): 90,
    ("Criminal Case", "Human Trafficking"): 85,
    ("Criminal Case", "Assault"): 80,
    ("Criminal Case", "Drug Trafficking"): 75,
    ("Criminal Case", "Arson"): 70,
    ("Criminal Case", "Theft"): 65,
    ("Criminal Case", "Cybercrime (Hacking, Phishing)"): 60,
    ("Civil Case", "Property Dispute"): 55,
    ("Civil Case", "Breach of Contract"): 50,
    ("Civil Case", "Landlord-Tenant Dispute"): 45,
    ("Civil Case", "Defamation"): 40,
    ("Civil Case", "Debt Recovery"): 35,
    ("Family Law Case", "Divorce"): 50,
    ("Family Law Case", "Child Custody"): 75,
    ("Family Law Case", "Domestic Violence"): 85,
    ("Family Law Case", "Alimony"): 40,
    ("Family Law Case", "Guardianship"): 65,
    ("Corporate Law Case", "Insider Trading"): 80,
    ("Corporate Law Case", "Shareholder Dispute"): 55,
    ("Corporate Law Case", "Merger and Acquisition"): 45,
    ("Corporate Law Case", "Breach of Fiduciary Duty"): 50,
    ("Intellectual Property Law", "Patent Infringement"): 60,
    ("Intellectual Property Law", "Trade Secret Theft"): 55,
    ("Intellectual Property Law", "Trademark Violation"): 50,
    ("Intellectual Property Law", "Copyright Infringement"): 45,
    ("Consumer Protection Law", "Product Liability"): 40,
    ("Consumer Protection Law", "Fraudulent Practices"): 45,
    ("Consumer Protection Law", "False Advertising"): 35,
    ("Consumer Protection Law", "Unfair Trade Practices"): 30,
    ("Environmental Law", "Climate Change Litigation"): 75,
    ("Environmental Law", "Pollution"): 70,
    ("Environmental Law", "Wildlife Protection"): 60,
    ("Environmental Law", "Waste Management"): 50,
    ("Taxation Law", "Tax Evasion"): 80,
    ("Taxation Law", "Tax Fraud"): 75,
    ("Taxation Law", "GST Non-Compliance"): 60,
    ("Taxation Law", "Property Tax Dispute"): 50,
    ("Employment Law", "Workplace Harassment"): 85,
    ("Employment Law", "Wrongful Termination"): 80,
    ("Employment Law", "Discrimination at Workplace"): 75,
    ("Employment Law", "Wage Dispute"): 60,
    ("Medical Malpractice", "Wrongful Death"): 95,
    ("Medical Malpractice", "Negligence in Treatment"): 90,
    ("Medical Malpractice", "Misdiagnosis"): 85,
    ("Medical Malpractice", "Surgical Error"): 80,
    ("Cyber Law", "Identity Theft"): 85,
    ("Cyber Law", "Data Breach"): 80,
    ("Cyber Law", "Cyberstalking"): 75,
    ("Cyber Law", "Online Fraud"): 70,
    ("Human Rights Law", "Right to Life Violation"): 95,
    ("Human Rights Law", "Police Brutality"): 90,
    ("Human Rights Law", "Refugee Rights Violation"): 80,
    ("Human Rights Law", "Freedom of Speech Violation"): 75,
    ("Immigration Law", "Illegal Immigration"): 70,
    ("Immigration Law", "Asylum Application Dispute"): 65,
    ("Immigration Law", "Deportation Appeal"): 60,
    ("Immigration Law", "Visa Fraud"): 50,
    ("Bankruptcy Law", "Fraudulent Bankruptcy"): 80,
    ("Bankruptcy Law", "Insolvency Filing"): 75,
    ("Bankruptcy Law", "Debt Restructuring"): 65,
    ("Bankruptcy Law", "Creditor Dispute"): 55,
    ("Personal Injury Law", "Workplace Injury"): 75,
    ("Personal Injury Law", "Product Liability Injury"): 70,
    ("Personal Injury Law", "Slip and Fall"): 60,
    ("Personal Injury Law", "Car Accident"): 50,
}
# Initialize sentiment analyzer
original_file = "New Microsoft Excel Worksheet.csv"
processed_file = "legal_text_classification_with_advanced_priorities.csv"

# Keywords and priority mapping (paste the dictionaries from the provided code)
# Initialize sentiment analyzer
analyser = SentimentIntensityAnalyzer()

# Function to check case type
def check_case_type(case_text):
    matched_cases = []
    for case_category, sub_cases in keywords.items():
        for sub_case, terms in sub_cases.items():
            for term in terms:
                if fuzz.partial_ratio(term.lower(), case_text.lower()) > 80:
                    matched_cases.append((case_category, sub_case))
                    break
    return matched_cases

# Function to process a single row
def process_row(row):
    try:
        case_text = row['case_text']
        matched_cases = check_case_type(case_text)

        if matched_cases:
            case_type = matched_cases[0][0]
            sub_type = matched_cases[0][1]
        else:
            case_type = ""
            sub_type = ""

        # Get sentiment scores
        vadersenti = analyser.polarity_scores(case_text)
        pos, neg, neu, compound = vadersenti['pos'], vadersenti['neg'], vadersenti['neu'], vadersenti['compound']
        sentimental_variable = 4 * neg + 3 * neu + 2 * pos + 3.5 * compound

        row.update({
            'Case_type': case_type,
            'Sub_type': sub_type,
            'pos': pos,
            'neg': neg,
            'neu': neu,
            'compound': compound,
            'sentimental_variable': sentimental_variable
        })
        return row
    except KeyError:
        return None

# Function to process the CSV file
def process_csv(input_file, output_file):
    csv.field_size_limit(10**6)

    with open(input_file, mode='r', newline='', encoding='utf-8') as infile:
        reader = csv.DictReader(infile)
        fieldnames = reader.fieldnames + ['Case_type', 'Sub_type', 'pos', 'neg', 'neu', 'compound', 'sentimental_variable']

        with open(output_file, mode='w', newline='', encoding='utf-8') as outfile:
            writer = csv.DictWriter(outfile, fieldnames=fieldnames)
            writer.writeheader()

            with Pool(processes=cpu_count()) as pool:
                results = pool.map(process_row, reader)
                filtered_results = filter(None, results)
                writer.writerows(filtered_results)

# Function to generate random datetime within the past year
def generate_random_datetime():
    current_datetime = datetime.now()
    days = random.randint(0, 365)
    hours = random.randint(0, 23)
    minutes = random.randint(0, 59)
    seconds = random.randint(0, 59)
    return current_datetime - timedelta(days=days, hours=hours, minutes=minutes, seconds=seconds)

# Function to calculate advanced priority
def calculate_advanced_priority(row):
    priority = row.get('priority_based_on_type', 0) or 0
    sentiment = row.get('sentimental_variable', 0) or 0
    time_difference = (datetime.now() - row.get('random_date')).total_seconds() / (60 * 60 * 24)  # Convert to days
    return 100 * priority + 50 * sentiment + 0.25 * time_difference

# Function to determine rate of emergency
def determine_rate_of_emergency(row, min_priority, max_priority):
    range1 = (max_priority + min_priority) / 3
    range2 = 2 * (max_priority + min_priority) / 3
    if row['advanced_priority'] < range1:
        return 'low'
    elif row['advanced_priority'] < range2:
        return 'mid'
    else:
        return 'high'

def assign_schedule(data):
    start_date = datetime.now()
    morning_slot = timedelta(hours=9)
    afternoon_slot = timedelta(hours=13)

    current_date = start_date
    time_slots = []

    for index, row in data.iterrows():
        if index % 2 == 0:
            assigned_time = current_date + morning_slot
        else:
            assigned_time = current_date + afternoon_slot
            current_date += timedelta(days=1)

        time_slots.append(assigned_time)

    data['schedule'] = time_slots
    return data

# Function to add a new schedule column without modifying existing data
def add_schedule_column():
    try:
        data = pd.read_csv(processed_file)
        if 'schedule' not in data.columns:
            data = assign_schedule(data)
            data.to_csv(processed_file, index=False)
            print("Schedule column added successfully.")
        else:
            print("Schedule column already exists.")
    except FileNotFoundError:
        print("Processed file not found. Please process the dataset first.")

# Main workflow to process the dataset
def process_dataset():
    # Step 1: Process the dataset
    intermediate_file = "legal_text_classification_with_types_and_sentiment.csv"
    process_csv(original_file, intermediate_file)

    # Step 2: Compute advanced priority and rate of emergency
    data = pd.read_csv(intermediate_file)

    # Add priority based on case type
    data['priority_based_on_type'] = data.apply(
        lambda row: 100 if row['Case_type'] == "Criminal Case" else 50, axis=1
    )

    # Add random dates
    data['random_date'] = data.apply(lambda _: generate_random_datetime(), axis=1)

    # Calculate advanced priority
    data['advanced_priority'] = data.apply(calculate_advanced_priority, axis=1)

    # Sort by advanced priority
    data = data.sort_values(by='advanced_priority', ascending=False)

    # Save the final processed file
    data.to_csv(processed_file, index=False)

    # Add the schedule column
    add_schedule_column()

# Route to display attributes by case_id
@app.route('/display', methods=['GET', 'POST'])
def display_case():
    if request.method == 'POST':
        case_id = request.form.get('case_id')
        try:
            data = pd.read_csv(processed_file)
        except FileNotFoundError:
            return "Processed data not found. Please process the dataset first."

        case_data = data[data['case_id'] == case_id]
        if not case_data.empty:
            return case_data.to_html()
        else:
            return f"No data found for case_id: {case_id}"
    return render_template('display.html')

# Route to add a new case and process it
@app.route('/add', methods=['GET', 'POST'])
def add_case():
    if request.method == 'POST':
        case_id = request.form.get('case_id')
        case_title = request.form.get('case_title')
        case_text = request.form.get('case_text')

        # Append new case to original dataset
        with open(original_file, 'a', newline='', encoding='utf-8') as file:
            writer = csv.writer(file)
            writer.writerow([case_id, case_title, case_text])

        # Process the dataset
        process_dataset()

        # Reload and display new case
        data = pd.read_csv(processed_file)
        new_case_data = data[data['case_id'] == case_id]
        if not new_case_data.empty:
            return new_case_data.to_html()
        else:
            return "Failed to process and display the new case."
    return render_template('add.html')

# Route to delete a case and process the dataset
@app.route('/delete', methods=['GET', 'POST'])
def delete_case():
    if request.method == 'POST':
        case_id = request.form.get('case_id')

        try:
            # Read the original dataset
            data = pd.read_csv(original_file)

            # Ensure case_id is matched correctly
            data.columns = data.columns.str.strip()
            data['case_id'] = data['case_id'].astype(str).str.strip()

            # Check if the case_id exists
            if case_id in data['case_id'].values:
                # Remove the case
                data = data[data['case_id'] != case_id]
                data.to_csv(original_file, index=False)

                # Reprocess the dataset
                process_dataset()

                return f"Case with ID '{case_id}' has been successfully deleted and the dataset updated."
            else:
                return f"No case found with ID '{case_id}'."
        except FileNotFoundError:
            return "Original data file not found. Please ensure the file exists."
        except Exception as e:
            return f"An unexpected error occurred: {str(e)}"

    return render_template('delete.html')

@app.route('/')
def index():
    return '''
    <!DOCTYPE html>
    <html lang="en">
    <head>
        <meta charset="UTF-8">
        <meta name="viewport" content="width=device-width, initial-scale=1.0">
        <title>Legal Text Classification</title>
        <script src="https://cdn.tailwindcss.com"></script>
    </head>
    <body class="bg-gray-100 min-h-screen flex items-center justify-center">
        <div class="bg-white shadow-md rounded-lg p-8 max-w-lg w-full">
            <h1 class="text-2xl font-bold mb-6 text-gray-800 text-center">Legal Text Classification</h1>
            
            <div class="space-y-4">
                <a href="/display" 
                    class="block w-full text-center bg-indigo-600 hover:bg-indigo-700 text-white font-medium py-2 px-4 rounded-md">
                    Display Case Attributes
                </a>
                
                <a href="/add" 
                    class="block w-full text-center bg-green-600 hover:bg-green-700 text-white font-medium py-2 px-4 rounded-md">
                    Add New Case
                </a>
                
                <a href="/delete" 
                    class="block w-full text-center bg-red-600 hover:bg-red-700 text-white font-medium py-2 px-4 rounded-md">
                    Delete Case
                </a>
            </div>
        </div>
    </body>
    </html>
    '''
if __name__ == "__main__":
    app.run(debug=True)
