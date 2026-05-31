import sqlite3
import random
from datetime import datetime, timedelta


def genereaza_baza_de_date():
    conn = sqlite3.connect('clinica_medicala.db')
    cursor = conn.cursor()

    cursor.execute("DROP TABLE IF EXISTS Vizite")
    cursor.execute("DROP TABLE IF EXISTS Clienti")
    cursor.execute("DROP TABLE IF EXISTS Abonamente")
    cursor.execute("DROP TABLE IF EXISTS Servicii")
    cursor.execute("DROP TABLE IF EXISTS Medici")

    cursor.execute('''
        CREATE TABLE Abonamente (
            id_abonament INTEGER PRIMARY KEY,
            tip TEXT NOT NULL,
            pret_lunar REAL NOT NULL,
            limita_consultatii INTEGER,
            include_analize INTEGER DEFAULT 0
        )
    ''')

    cursor.execute('''
        CREATE TABLE Medici (
            id_medic INTEGER PRIMARY KEY,
            nume TEXT NOT NULL,
            prenume TEXT NOT NULL,
            specialitate TEXT NOT NULL
        )
    ''')

    cursor.execute('''
        CREATE TABLE Servicii (
            id_serviciu INTEGER PRIMARY KEY,
            denumire TEXT NOT NULL,
            cost_clinica REAL NOT NULL,
            categorie TEXT,
            specialitate TEXT NOT NULL
        )
    ''')

    cursor.execute('''
        CREATE TABLE Clienti (
            id_client INTEGER PRIMARY KEY,
            nume TEXT NOT NULL,
            prenume TEXT NOT NULL,
            varsta INTEGER,
            gen TEXT,
            segment TEXT,
            id_abonament INTEGER,
            data_inscriere DATE,
            activ INTEGER DEFAULT 1,
            FOREIGN KEY (id_abonament) REFERENCES Abonamente(id_abonament)
        )
    ''')

    cursor.execute('''
        CREATE TABLE Vizite (
            id_vizita INTEGER PRIMARY KEY AUTOINCREMENT,
            id_client INTEGER NOT NULL,
            id_serviciu INTEGER NOT NULL,
            id_medic INTEGER,
            data_vizita DATE,
            FOREIGN KEY (id_client) REFERENCES Clienti(id_client),
            FOREIGN KEY (id_serviciu) REFERENCES Servicii(id_serviciu),
            FOREIGN KEY (id_medic) REFERENCES Medici(id_medic)
        )
    ''')

    abonamente = [
        (1, 'Basic', 99, 2, 0),
        (2, 'Standard', 179, 4, 1),
        (3, 'Premium', 349, 10, 1),
        (4, 'Corporate', 249, 6, 1),
        (5, 'Senior', 199, 8, 1)
    ]
    cursor.executemany("INSERT INTO Abonamente VALUES (?,?,?,?,?)", abonamente)

    medici = [
        (1, 'Ionescu', 'Mihai', 'Cardiologie'),
        (2, 'Popescu', 'Elena', 'Cardiologie'),
        (3, 'Dumitrescu', 'Andrei', 'Ortopedie'),
        (4, 'Stan', 'Cristina', 'Ortopedie'),
        (5, 'Marin', 'Gabriel', 'Dermatologie'),
        (6, 'Radu', 'Ioana', 'Dermatologie'),
        (7, 'Constantin', 'Alexandru', 'Medicina Generala'),
        (8, 'Tudor', 'Maria', 'Medicina Generala'),
        (9, 'Voicu', 'Daniel', 'Neurologie'),
        (10, 'Gheorghe', 'Silvia', 'Neurologie'),
    ]
    cursor.executemany("INSERT INTO Medici VALUES (?,?,?,?)", medici)

    # Servicii extinse cu coloana specialitate
    servicii = [
        # Medicina Generala
        (1,  'Consultatie medicina generala',  80,  'consultatie',  'Medicina Generala'),
        (2,  'Analize sange standard',         120, 'analize',      'Medicina Generala'),
        (3,  'Analize complete',               280, 'analize',      'Medicina Generala'),
        # Cardiologie
        (4,  'Consultatie cardiologie',        180, 'consultatie',  'Cardiologie'),
        (5,  'EKG',                            90,  'cardiologie',  'Cardiologie'),
        (6,  'Ecografie cardiaca',             350, 'imagistica',   'Cardiologie'),
        (7,  'Holter 24h',                     280, 'cardiologie',  'Cardiologie'),
        # Ortopedie
        (8,  'Consultatie ortopedie',          160, 'consultatie',  'Ortopedie'),
        (9,  'Radiografie',                    100, 'imagistica',   'Ortopedie'),
        (10, 'RMN articular',                  650, 'imagistica',   'Ortopedie'),
        (11, 'Fizioterapie sedinta',            70,  'recuperare',   'Ortopedie'),
        # Dermatologie
        (12, 'Consultatie dermatologie',       140, 'consultatie',  'Dermatologie'),
        (13, 'Dermatoscopie',                  120, 'investigatie', 'Dermatologie'),
        (14, 'Procedura laser',                300, 'procedura',    'Dermatologie'),
        # Neurologie
        (15, 'Consultatie neurologie',         200, 'consultatie',  'Neurologie'),
        (16, 'EEG',                            180, 'investigatie', 'Neurologie'),
        (17, 'CT cerebral',                    450, 'imagistica',   'Neurologie'),
        (18, 'RMN cerebral',                   700, 'imagistica',   'Neurologie'),
    ]
    cursor.executemany("INSERT INTO Servicii VALUES (?,?,?,?,?)", servicii)

    # Map specialitate -> id_medic
    medici_pe_specialitate = {
        'Medicina Generala': [7, 8],
        'Cardiologie':       [1, 2],
        'Ortopedie':         [3, 4],
        'Dermatologie':      [5, 6],
        'Neurologie':        [9, 10],
    }

    # Map specialitate -> servicii preferate per grup de varsta
    servicii_per_specialitate = {
        'varstnic': {
            'Cardiologie':    [4, 5, 6, 7],
            'Ortopedie':      [8, 9, 10, 11],
            'Neurologie':     [15, 16, 17, 18],
            'Medicina Generala': [1, 2, 3],
        },
        'adult': {
            'Medicina Generala': [1, 2, 3],
            'Dermatologie':   [12, 13, 14],
            'Ortopedie':      [8, 9, 11],
            'Cardiologie':    [4, 5],
        }
    }

    nume_lista = ["Popescu", "Ionescu", "Popa", "Dumitrescu", "Stan",
                  "Marin", "Radu", "Nicolae", "Constantin", "Matei",
                  "Gheorghe", "Stoica", "Dinu", "Tudor", "Voicu"]
    prenume_m = ["Ion", "Andrei", "Mihai", "Gabriel", "Alexandru", "Cristian", "Daniel"]
    prenume_f = ["Maria", "Elena", "Ana", "Cristina", "Ioana", "Adriana", "Silvia"]

    clienti_data = []
    for i in range(1, 151):
        nume = random.choice(nume_lista)
        gen = random.choice(['M', 'F'])
        prenume = random.choice(prenume_m if gen == 'M' else prenume_f)
        varsta = random.randint(22, 78)

        if varsta >= 65:
            segment = 'Senior'
            id_ab = 5
        elif random.random() < 0.3:
            segment = 'Corporate'
            id_ab = 4
        else:
            segment = 'Individual'
            id_ab = random.choices([1, 2, 3], weights=[0.4, 0.4, 0.2])[0]

        zile_in_urma = random.randint(30, 730)
        data_inscriere = (datetime.now() - timedelta(days=zile_in_urma)).strftime('%Y-%m-%d')
        activ = 1 if random.random() > 0.1 else 0

        clienti_data.append((i, nume, prenume, varsta, gen, segment, id_ab, data_inscriere, activ))

    cursor.executemany("INSERT INTO Clienti VALUES (?,?,?,?,?,?,?,?,?)", clienti_data)

    vizite_data = []
    data_curenta = datetime.now()

    for id_client in range(1, 151):
        cursor.execute("SELECT segment, varsta FROM Clienti WHERE id_client = ?", (id_client,))
        segment, varsta = cursor.fetchone()

        if segment == 'Senior':
            nr_vizite = random.randint(3, 12)
        elif segment == 'Corporate':
            nr_vizite = random.randint(1, 5)
        else:
            nr_vizite = random.randint(0, 7)

        grup = 'varstnic' if varsta > 60 else 'adult'
        specialitati_disponibile = list(servicii_per_specialitate[grup].keys())

        for _ in range(nr_vizite):
            specialitate_aleasa = random.choice(specialitati_disponibile)
            id_serviciu = random.choice(servicii_per_specialitate[grup][specialitate_aleasa])
            id_medic = random.choice(medici_pe_specialitate[specialitate_aleasa])

            zile_in_urma = random.randint(1, 365)
            data_vizita = (data_curenta - timedelta(days=zile_in_urma)).strftime('%Y-%m-%d')

            vizite_data.append((id_client, id_serviciu, id_medic, data_vizita))

    cursor.executemany(
        "INSERT INTO Vizite (id_client, id_serviciu, id_medic, data_vizita) VALUES (?,?,?,?)",
        vizite_data
    )

    conn.commit()
    conn.close()
    print("Baza de date creata: 150 clienti, ~600 vizite, 5 specialitati, 10 medici")


if __name__ == "__main__":
    genereaza_baza_de_date()
