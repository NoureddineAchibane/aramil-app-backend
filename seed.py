"""
seed.py — Génère des données de test pour Aramilat
Usage : python seed.py
"""
import csv, uuid, os, random

DATA_DIR = os.path.join(os.path.dirname(__file__), "data")
os.makedirs(DATA_DIR, exist_ok=True)

A_FIELDS = ["id","nom","prenom","date_naissance","cin","date_deces_mari",
            "nom_mari","prenom_mari","adresse","telephone","notes"]
E_FIELDS = ["id","aramila_id","nom","prenom","sexe","date_naissance",
            "taille_vetements","taille_chaussures"]

NOMS = ["Benali","El Amrani","Tahiri","Bouchaib","Cherkaoui","Mansouri",
        "Idrissi","Zouaoui","Khalfi","Rachidi","Berrada","Lahlou",
        "Moussaoui","Kettani","Benjelloun","Ouali","Alami","Tazi","Fathi","Hajji"]
PRENOMS_F = ["Fatima","Khadija","Aisha","Meryem","Zineb","Soumia","Loubna",
             "Houda","Nadia","Sara","Imane","Btissam","Rajae","Widad","Naima",
             "Latifa","Hafida","Zohra","Fatiha","Malika"]
PRENOMS_M = ["Mohammed","Ahmed","Hassan","Youssef","Omar","Khalid","Rachid",
             "Hamid","Abdelkader","Mustapha","Abdellah","Brahim","Mehdi",
             "Amine","Karim","Tariq","Samir","Nabil","Fouad","Aziz"]
PRENOMS_ENF_G = ["Youssef","Adam","Imad","Rayane","Hamza","Bilal","Othmane",
                  "Zakaria","Taha","Anas","Ilias","Soufiane","Reda","Khalil"]
PRENOMS_ENF_F = ["Mariam","Lina","Hana","Nour","Aya","Salma","Rania",
                  "Dina","Rim","Ghita","Yasmine","Amina","Dounia","Chaimaa"]

VILLES = ["Casablanca, Hay Hassani","Rabat, Hay Riad","Fès, Batha",
          "Marrakech, Guéliz","Agadir, Talborjt","Tanger, Malabata",
          "Meknès, Hamria","Oujda, Lazaret","Salé, Tabriquet",
          "Kenitra, Maamoura","Témara, Hay Nahda","Béni Mellal, Centre"]
TAILLES_VET = ["2 ans","3 ans","4 ans","5 ans","6 ans","7 ans","8 ans",
               "10 ans","12 ans","14 ans","XS","S","M","L","XL"]
NOTES_LIST = [
    "Cas social prioritaire, famille nombreuse.",
    "Suivi médical régulier requis.",
    "Enfants scolarisés, bons résultats.",
    "Situation stable, aucune remarque particulière.",
    "Bénéficiaire d'aides alimentaires mensuelles.",
    "Problème de logement signalé.",
    "Mari décédé dans un accident de travail.",
    "Famille relocalisée depuis 2022.",
    "",""  # quelques sans notes
]

def rand_date(y1=1955, y2=1985):
    y = random.randint(y1,y2)
    m = random.randint(1,12)
    d = random.randint(1,28)
    return f"{y}-{m:02d}-{d:02d}"

def rand_deces(y1=2010, y2=2023):
    return rand_date(y1,y2)

def rand_cin():
    letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
    return f"{random.choice(letters)}{random.randint(100000,999999)}"

def rand_tel():
    return f"06{random.randint(10000000,99999999)}"

aramilat = []
for _ in range(30):
    aid = str(uuid.uuid4())
    nom = random.choice(NOMS)
    prenom = random.choice(PRENOMS_F)
    nom_mari = random.choice(NOMS)
    prenom_mari = random.choice(PRENOMS_M)
    aramilat.append({
        "id": aid,
        "nom": nom,
        "prenom": prenom,
        "date_naissance": rand_date(1955,1985),
        "cin": rand_cin(),
        "date_deces_mari": rand_deces(),
        "nom_mari": nom_mari,
        "prenom_mari": prenom_mari,
        "adresse": random.choice(VILLES),
        "telephone": rand_tel(),
        "notes": random.choice(NOTES_LIST),
    })

enfants = []
for a in aramilat:
    nb = random.choices([0,1,2,3,4,5], weights=[5,15,30,25,15,10])[0]
    for _ in range(nb):
        sexe = random.choice(["M","F"])
        prenom_e = random.choice(PRENOMS_ENF_G if sexe=="M" else PRENOMS_ENF_F)
        age = random.randint(2,18)
        yn = 2024 - age
        tv_idx = max(0, min(age-2, len(TAILLES_VET)-1))
        taille_vet = TAILLES_VET[tv_idx]
        pointure = str(max(22, min(44, 22 + age)))
        enfants.append({
            "id": str(uuid.uuid4()),
            "aramila_id": a["id"],
            "nom": a["nom"],
            "prenom": prenom_e,
            "sexe": sexe,
            "date_naissance": f"{yn}-{random.randint(1,12):02d}-{random.randint(1,28):02d}",
            "taille_vetements": taille_vet,
            "taille_chaussures": pointure,
        })

with open(os.path.join(DATA_DIR,"aramilat.csv"),"w",newline="",encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=A_FIELDS); w.writeheader(); w.writerows(aramilat)
with open(os.path.join(DATA_DIR,"enfants.csv"),"w",newline="",encoding="utf-8") as f:
    w = csv.DictWriter(f, fieldnames=E_FIELDS); w.writeheader(); w.writerows(enfants)

print(f"✅ {len(aramilat)} aramilat générées")
print(f"✅ {len(enfants)} enfants générés")
print(f"📁 Données dans : {DATA_DIR}")
