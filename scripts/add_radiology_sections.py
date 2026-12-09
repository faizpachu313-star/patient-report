"""Add the 'RADIOLOGY DATA - OUT PATIENTS' section (Oct-2026 model) under every month sheet.

Data transcribed from the Spectrum Center referral sheets / radiology screenshots.
Styles are copied from the Oct-2026 sheet, which is the design-system source of truth.

Usage: python scripts/add_radiology_sections.py <master.xlsx>
"""
import sys
from copy import copy
from datetime import datetime

import openpyxl
from openpyxl.comments import Comment

# (dd.mm.yyyy, file no, name, examination, bill AED[, note])
# Names cut off in the source are shortened to first + second name (repo rule).
RADIOLOGY = {
    "Nov-2025": [
        ("24.11.2025", "506431213", "SYED MD AWLAD", "CT", 433),
    ],
    "Dec-2025": [
        ("22.12.2025", "TMC092095", "MALIK JAN DILBAR KHAN", "MRI", 782),
        ("26.12.2025", "TMC125661", "NIJU KALLATT AYYAPPAKUTTY AYYAPPAKUTTY", "MRI", 782),
        ("24.12.2025", "TMC125594", "MUHAMMAD RAMZAN MUHAMMAD YOUNAS", "MRI", 782),
        ("06.12.2025", "TMC124715", "SHATRUDHAN SINGH PRABHANSH SINGH", "MRI", 854),
        ("07.12.2025", "TMC124762", "RINA NURHAYATI", "MRI", 835),
        ("06.12.2025", "TMC124708", "RAFID KHAN SAIF UR REHMAN", "MRI", 782),
        ("07.12.2025", "TMC124773", "FUAD ALI PULLOT SHOUKATH ALI PULLOT", "MRI", 782),
        ("10.12.2025", "TMC124961", "AKRAM NAGI NAKHLA IBRAHIM", "MRI", 854),
        ("13.12.2025", "TMC125068", "SHAH MUHAMMAD KHAN MUHAMMAD", "MRI", 854),
        ("13.12.2025", "TMC125104", "MUHAMMAD QAMAR MEHMOOD KHAN MUHAMMAD", "MRI", 782),
        ("17.12.2025", "TMC125293", "SHAHBAZ ALI ASGHAR ALI", "MRI", 795),
        ("17.12.2025", "TMC125307", "MUHAMMAD HASEEB", "MRI", 782),
        ("18.12.2025", "TMC125354", "SEYED KADER MOHAIDEEN SEYED", "MRI", 854),
        ("22.12.2025", "TMC125471", "NITIN KUMAR RAM PAL", "CT", 459),
        ("28.12.2025", "125725", "Mr TASHADDAK HOSSAIN", "MRI", 854),
        ("28.12.2025", "TMC125743", "MUSHTAQ MUHAMMAD WAZIR MUHAMMAD", "MRI", 854),
        ("31.12.2025", "TMC125914", "MOHAMMED OBAID", "MRI", 835,
         "Source sheet (Sep-Dec 2025 / Jan 2026) shows 31.12.2026; taken as 31-Dec-2025."),
    ],
    "Jan-2026": [
        ("02.01.2026", "TMC125957", "AYUB ALI", "MRI", 782),
        ("01.01.2026", "TMC070248", "FAHEED MUHAMMED", "MRI", 795),
    ],
    "Feb-2026": [
        ("01.02.2026", "127513", "Mr MUHAMMAD RIAZ", "MRI LUMBR C-", 782),
        ("02.02.2026", "127526", "Mr ZAHEER ABBAS GHULAM HUSSAIN", "MRI CRV C-", 795),
        ("02.02.2026", "127562", "Mr GIR BAHADUR DAMAI", "MRI LUMBR C-", 782),
        ("04.02.2026", "127667", "Mr NAQEEB ULLAH", "MRI LUMBR C-", 782),
        ("04.02.2026", "127661", "Mr MOHAMMED SHAYED", "MRI SHOULDER", 835),
        ("05.02.2026", "127680", "Mr AHMED ATTAULLA ALI AKBAR ATTAULLA", "MRI SHOULDER C-", 835),
        ("08.02.2026", "127796", "Mr SURENDRA YADAV BISUNDEYAL YADAV", "MRI LMBR C-", 782),
        ("08.02.2026", "127808", "Mr IBRAR AHMED KHAN", "MRI SHOULDER", 835),
        ("08.02.2026", "127810", "Mr SALMAN AHMAD FAIZAN AHMAD", "MRI LMBR C-", 782),
        ("09.02.2026", "127855", "Mr AURANGZEB QAMAR ZAMAN", "MRI LMBR C-", 782),
        ("10.02.2026", "127901", "Mr ZULFIQAR ALI", "MRI LUMBR C-", 782),
        ("12.02.2026", "128013", "Mr ABDUL ROUF", "MRI LUMBR C-", 782),
        ("12.02.2026", "4133", "Mr ARBAN ALI ABDUL RASHID", "MRI LUMBR C-", 782),
        ("12.02.2026", "128028", "Mr MUHAMMAD ASLAM", "MRI LUMBR C-", 782),
        ("12.02.2026", "128038", "Mr SOHIDUL ISLAM", "MRI SHOULDER", 835),
        ("13.02.2026", "128050", "UMER ZAD khan", "MRI KNEE C-", 854),
        ("14.02.2026", "128077", "Mr SADE KHAN RAZI KHAN", "MRI LMBR C-", 782),
        ("14.02.2026", "7366", "Mr BAHADAR ZAMAN", "MRI LUMBR C-", 782),
        ("16.02.2026", "128224", "Ms ANAGHA PANDARIKKAL", "MRI CRV C-", 795),
        ("17.02.2026", "128317", "Mr SHOYAIB ABUL KASHEM BIBI", "MRI LUMBR C-", 782),
        ("22.02.2026", "128499", "Mr MUHAMMED FAYYAS PUTHALATHTHAZHE", "MRI LMBR C-", 782),
        ("22.02.2026", "128508", "Mr SOMON BADSHA MIAH", "MRI KNEE C-", 854),
        ("22.02.2026", "128528", "Mr SHAHID ULLAH ABU SYED", "MRI R HAND", 891),
        ("24.02.2026", "128650", "Mr MOSLEH UDDIN", "MRI LUMBR C-", 782),
    ],
    "Mar-2026": [
        ("08.03.2026", "129054", "Mr UMAR HUSSAIN MIR BAZ", "MRI LMBR C-", 782),
        ("09.03.2026", "129096", "Mr ARSHAD KHAN SAR ZAMIN", "MRI LMBR C-", 782),
        ("10.03.2026", "129125", "Mr ALI AWAIS MUHAMMAD MEHBOOB", "MRI CRV C-", 795),
        ("12.03.2026", "129219", "Mr MOHAMMED NURUN NABI", "MRI CRV C-", 795),
        ("14.03.2026", "129247", "Mr MD MUBASHIR ALI YARIS ALI", "MRI FEMUR C-", 854),
        ("15.03.2026", "129285", "Mr MOHIN UDDIN", "MRI KNEE", 854),
        ("15.03.2026", "129286", "Mr EHAB FOUAD", "MRI LUMBR C-", 782),
        ("18.03.2026", "129403", "Mr MOHAMMED UDDIN", "MRI LUMBR C-", 782),
        ("22.03.2026", "129461", "Mr ARSALA KHAN", "MRI LUMBR C-", 782),
        ("24.03.2026", "129540", "Mr GANGADHAR ARRAM", "MRI LUMBR C-", 782),
        ("30.03.2026", "104157", "Mr YOUSUF MIAH", "MRI CRV C-", 795),
        ("30.03.2026", "129728", "Mr SHAFEEK PUTHUKKUDY", "MRI KNEE C-", 854),
        ("31.03.2026", "129756", "Mr UMAR YASEEN PIR BAD KHAN", "MRI LUMBR C-", 782),
    ],
    "Apr-2026": [
        ("01.04.2026", "128650", "Mr MOSLEH UDDIN AHMED", "MRI CRV C-", 795),
        ("02.04.2026", "129825", "Mr NAEEM SHAHZAD", "MRI LUMBR C-", 782),
        ("03.04.2026", "129852", "QASIM ALI BARKAT ALI", "MRI LEFT KNEE C-", 854),
        ("05.04.2026", "129927", "Mr ALI ASGHAR", "MRI LUMBR C-", 782),
        ("06.04.2026", "129965", "MUHAMMAD RAFIQ", "MRI LMBR C-", 782),
        ("11.04.2026", "130174", "Mr ZAFAR IQBAL MUHAMMAD", "MRI CRV C-", 795),
        ("15.04.2026", "130399", "Mr SAHIBZADA HIDAYAT", "MRI SHOULDER", 835),
        ("16.04.2026", "130458", "Mr SIYA RAM MURARI LAL", "MRI SHOULDER", 835),
        ("23.04.2026", "130777", "Mr HAJI REHMAN PIAO GUL", "MRI LUMBR C-", 782),
        ("27.04.2026", "130946", "Mr DINESH GOUD AMPALLY", "CT ABD & PLVS C-", 459),
        ("27.04.2026", "130994", "Mr MUHAMMAD IMRAN", "MRI LUMBR C-", 782),
        ("30.04.2026", "35346", "Mr MASHAD HALEEM HAYAT GUL", "MRI CRV C-", 795),
        ("30.04.2026", "54685", "Mr SAQIB SAEED MUHAMMAD SAEED", "MRI LT SHOULDER C-", 835),
        ("30.04.2026", "131116", "Mr SALIM KHAN AZIZ KHAN", "MRI SHOULDER", 835),
    ],
    "May-2026": [
        ("01.05.2026", "784-1979-5848498-8", "ANOWAR ABDUR ROB", "MRI", 854),
        ("05.05.2026", "784-1990-6593182-8", "ABID ULLAH MUNIR KHAN", "MRI", 854),
        ("05.05.2026", "784-1988-1479579-9", "VINOD VISWAMBHARAN VISWAMBHARAN NANU", "MRI", 782),
        ("12.05.2026", "784-1971-4871317-1", "RAJU BADDE BADDE DHARMA RAJU", "MRI", 795),
        ("08.05.2026", "784-1983-8290646-3", "ABDUL HAMID SHER JAN", "MRI", 782),
        ("21.05.2026", "784-1984-8507697-4", "ANWAR HOSSAIN KHAYER MIAH", "MRI", 746),
        ("10.05.2026", "784-1986-2851947-6", "MOHAMMED NURUN NABI NURUL AMIN", "MRI", 854),
        ("10.05.2026", "784-1977-9508054-4", "HABIBUR RAHAMAN NOOR MOHAMMED", "MRI", 782),
        ("11.05.2026", "784-1992-8031576-5", "IMRAN IQBAL KHAN", "MRI", 782),
        ("16.05.2026", "784-1988-8379697-5", "WASEEMULLAH FATEH KHAN", "MRI", 854),
        ("23.05.2026", "784-1989-2468094-9", "ALBANUS IFEANYI UZOMA", "MRI", 854),
        ("14.05.2026", "784-1991-5068348-2", "ARVIND KUMAR GUPTA RAM CHHABILA GUPTA", "MRI", 782),
        ("26.05.2026", "784-1992-0657616-9", "SONU KUMAR PARMESHVAR", "MRI", 782),
        ("23.05.2026", "784-1986-2854657-8", "FIROZ SALMANI", "MRI", 795),
        ("30.05.2026", "784-1982-6868161-0", "MOHAMMAD SALAH ALBNIA", "MRI", 782),
        ("30.05.2026", "784-1980-9063969-5", "YAR GUL JAN SAKHTA JAN", "MRI", 854),
    ],
    "Jun-2026": [
        ("01.06.2026", "784-1987-1405216-8", "MOHAMMED SHAYED HOSSEN SHAFIUR RAHMAN", "MRI", 782),
        ("06.06.2026", "784-1990-7249497-6", "MUHAMMAD MUSTAFA MUHAMMAD MANZOOR", "MRI", 835),
        ("10.06.2026", "784-2000-7203636-9", "USMAN ALI MUHAMMAD ASHRAF", "MRI", 795),
        ("25.06.2026", "784-1966-7194295-9", "Mr RAJU BALAKRISHNASAMY", "MRI", 854),
        ("10.06.2026", "784-1989-6832091-5", "EDRIS HAIDER KHEL", "MRI", 854),
        ("10.06.2026", "784-1987-8032685-0", "JANAT ULLAH MUHAMMAD YOUNAS", "MRI", 782),
        ("16.06.2026", "784-1994-4360482-4", "MOHAMMAD NUR KADER MOHAMMAD DANA MEAH", "MRI", 854),
        ("25.06.2026", "784-1983-5830687-0", "MANJUR ANSARI", "MRI", 871),
        ("21.06.2026", "784-1990-3624127-3", "YAR MUHAMMAD NIAZ MUHAMMAD", "MRI", 854),
        ("25.06.2026", "784-1992-1529043-0", "BARSHA SHRESTHA", "MRI", 782),
        ("28.06.2026", "784-1992-3107036-0", "NOOR UL HADI FAZALE RAHIM", "MRI", 782),
    ],
    # From faz1_1.xlsx, Sheet1 (July out-patient radiology with bills; total 12,133)
    "Jul-2026": [
        ('02.07.2026', 'TVIP01013613', 'ZEINA RYAD FAISAL', 'RADIOLOGY', 290),
        ('02.07.2026', 'TVIP00828207', 'ALAA OSMAN ELSHEIKH IDRES HAMID', 'RADIOLOGY', 390),
        ('02.07.2026', 'TVIP01013619', 'UZMA MUSTAQEEM MOHD MUSTAQEEM', 'RADIOLOGY', 290),
        ('02.07.2026', 'TVIP01013557', 'FATIMA SHAMSELDIN YASIN SALIH', 'RADIOLOGY', 250),
        ('05.07.2026', 'TVIP00960186', 'JASMIN TOLENTINO TOLENTINO', 'RADIOLOGY', 388),
        ('05.07.2026', 'TVIP01003058', 'LILIAN RADWAN', 'RADIOLOGY', 300),
        ('06.07.2026', 'TVIP01014010', 'AKHILA SUKUMARAN', 'RADIOLOGY', 388, "Name in source: 'AKHILA SUKUMARAN NAIR SUKUMARAN NAIR R'."),
        ('06.07.2026', 'TVIP01014023', 'SUPRIYA KARAPU LAXMINARAYANA PULI', 'RADIOLOGY', 263),
        ('06.07.2026', 'TVIP01014060', 'SUMIA BIBI INAYAT', 'RADIOLOGY', 200),
        ('07.07.2026', 'TVIP01014259', 'ASIA BIBI MUHAMMAD SHAFIQ', 'RADIOLOGY', 290),
        ('08.07.2026', 'TVIP01014327', 'HIBA MUSTAFA HAMZA BABIKER', 'RADIOLOGY', 388),
        ('09.07.2026', 'TVIP01014503', 'SALMA JUNAID JUNAID REHMAN', 'RADIOLOGY', 388),
        ('10.07.2026', '575446', 'ZAINAB TAYUB', 'RADIOLOGY', 390, "Name in source: 'ZAINAB TAYUBANSARI SURENDRAKEDARE'."),
        ('10.07.2026', 'TVIP01014624', 'AHSANAH RAHMAN AZIZUR RAHMAN', 'RADIOLOGY', 290, "Name in source: 'AHSANAH RAHMANAZIZUR RAHMAN'. File no. written '1014624' in source; same patient's file in Sep-2026 is TVIP01014624."),
        ('12.07.2026', 'TVIP00869004', 'UMMA SALMA ALI AHAMED', 'RADIOLOGY', 380),
        ('12.07.2026', 'TVIP01014932', 'LISAMOL STEPHEN STEPHEN', 'RADIOLOGY', 290),
        ('13.07.2026', 'TVIP01014947', 'MERCY KPETA', 'RADIOLOGY', 262),
        ('13.07.2026', 'TVIP01012388', 'JASEENA THUNDA KACHI ABDULLA OLIYANTAKATH UMMER', 'RADIOLOGY', 388),
        ('13.07.2026', 'TVIP01014948', 'SONIKA PULAMI', 'RADIOLOGY', 388),
        ('15.07.2026', 'TVIP01015265', 'OLA FOUAD ALREFAI', 'RADIOLOGY', 380),
        ('15.07.2026', 'TVIP00646958', 'SHERRY ANN SABADO CARAIG', 'RADIOLOGY', 230),
        ('16.07.2026', 'TVIP01015380', 'ROUA MHD KHALED ALBUKAEY', 'RADIOLOGY', 350),
        ('16.07.2026', 'TVIP01015398', 'AMEENA PADINJAREVATTATHEPUT HUKKAS', 'RADIOLOGY', 290),
        ('16.07.2026', 'TVIP01015411', 'FATHIMA SHAHALA POLAKARANDI MARSHOO', 'RADIOLOGY', 290),
        ('17.07.2026', '789835', 'SHAHEERA SHAHUL SHAHUL HAMEED', 'RADIOLOGY', 390),
        ('19.07.2026', 'TVIP01012816', 'JYOTHIKA GUDISE POSHANNA GUDISE', 'RADIOLOGY', 390),
        ('22.07.2026', 'TVIP01012502', 'MARYAM MOHAMMAD AKBAR', 'RADIOLOGY', 390),
        ('22.07.2026', 'TVIP01016198', 'HANAN MOHAMMED SAEED BALHAF', 'RADIOLOGY', 390),
        ('22.07.2026', 'TVIP01016227', 'HIRA SALEEM SHOAIB', 'RADIOLOGY', 390),
        ('23.07.2026', 'TVIP01016247', 'JEMILA GEMADO ROBA', 'RADIOLOGY', 260),
        ('23.07.2026', 'TVIP01016332', 'KAMAL JANA FAZALI', 'RADIOLOGY', 390),
        ('23.07.2026', 'TVIP01016349', 'WASEEMA HAIDARY', 'RADIOLOGY', 390),
        ('24.07.2026', '1016375', 'JANNATUN', 'RADIOLOGY', 390),
        ('26.07.2026', 'TVIP01016542', 'ASMA ALTAHER SAAD HAMZA', 'RADIOLOGY', 390),
        ('26.07.2026', 'TVIP01016557', 'NAZIA MIR WALI KHAN', 'RADIOLOGY', 260),
        ('30.07.2026', 'TVIP00791418', 'RAHILA MOHAMMED MULLA MOHAMMED ALI', 'RADIOLOGY', 350),
    ],
    # From Faiz_Patient_Data_August-2026 (no bill amounts in source)
    "Aug-2026": [
        ('03.08.2026', 'TVIP01017700', 'Faisal Khaled Awad Salem Alhanaee', 'MRI', None),
        ('05.08.2026', 'TVIP00383558', 'Noura Ramadan Mohammed Alblooshi', 'MRI', None),
        ('05.08.2026', 'TVIP01012803', 'Farseena Abdul', 'US PREGNANT', None),
        ('05.08.2026', 'TVIP00899382', 'Bushra Abdul', 'US PREGNANT', None),
        ('05.08.2026', 'TVIP01017948', 'Eslam Salahaldin', 'US PREGNANT', None),
        ('05.08.2026', 'TVIP01017956', 'Yassmin Wael', 'US PREGNANT', None),
        ('05.08.2026', 'TVIP01012463', 'Mai Youssef', 'US PREGNANT', None),
        ('06.08.2026', 'TVIP00870626', 'Aysha Saeed Abdulla Yaser Alkaabi', 'MRI', None),
        ('06.08.2026', 'TVIP01018050', 'Theertha Puthiyapuray', 'US PREGNANT', None),
        ('06.08.2026', 'TVIP00898744', 'Nihala Sherin Kaipadan Chalil', 'US PREGNANT', None, "Moved from Aug visits: the August-2026 file lists this as a radiology referral (name there 'Nihala Sherin'; full name from the marketing file)."),
        ('06.08.2026', 'TVIP00922585', 'Beverly Ngajo Albaracin', 'US PREGNANT', None),
        ('08.08.2026', '784-1985-3403496-6', 'Jay Singh Bohara', 'MRI', None),
        ('08.08.2026', 'TVIP01018290', 'Niha Fathima', 'US PREGNANT', None),
        ('08.08.2026', 'TVIP01018291', 'Noufiya Salahudeen', 'US PREGNANT', None),
        ('09.08.2026', 'TVIP00063874', 'Amal Abdallah Alnuaimi', 'MRI', None),
        ('09.08.2026', '526008408', 'Mai Suhail Mohammed Al Muharrami', 'MRI', None),
        ('10.08.2026', '784-1986-5350376-7', 'Bipon Kumar Barua Sunil Barua', 'MRI', None),
        ('10.08.2026', '784-1980-4036273-7', 'Fazal Jan Zahir Jan', 'CT', None),
        ('12.08.2026', 'TRM027700', 'Shanda Abdulla Khamis', 'MRI', None),
        ('12.08.2026', 'TVIP01018828', 'Sadia Sultana', 'US PREGNANT', None),
        ('12.08.2026', 'TVIP01015684', 'Sadia Bibi', 'US PREGNANT', None),
        ('13.08.2026', '506437977', 'Rubayea Salem Rubayea Aldhaheri', 'MRI', None),
        ('13.08.2026', 'TVIP01018885', 'Semeena Varambanalu', 'US PREGNANT', None),
        ('13.08.2026', 'TVIP01018920', 'Malaz Elbager', 'US PREGNANT', None),
        ('16.08.2026', 'TVIP01019170', 'Shamla Kallarakkal', 'US PREGNANT', None),
        ('16.08.2026', 'TVIP01019178', 'Muhsina Thattarathod', 'US PREGNANT', None),
        ('16.08.2026', 'TVIP01012813', 'Noor Bina', 'US PREGNANT', None),
        ('16.08.2026', 'TVIP01019155', 'Tanjina Akther', 'US TRANSVAGINAL', None),
        ('17.08.2026', '784-2006-3523149-9', 'Sonu Jagga Singh', 'CT', None),
        ('17.08.2026', 'TVIP01019287', 'Aisha Sarwar', 'US PREGNANT', None),
        ('18.08.2026', '566707100', 'Aisha Mohamed Abdulghani', '3-MRI', None, 'Source gives file 566707100 for both Aisha Mohamed Abdulghani and Aidah Eisa Saleh Alruqaishi on 18 Aug.'),
        ('18.08.2026', '566707100', 'Aidah Eisa Saleh Alruqaishi', '3-MRI', None, 'Source gives file 566707100 for both Aisha Mohamed Abdulghani and Aidah Eisa Saleh Alruqaishi on 18 Aug.'),
        ('19.08.2026', '506194419', 'Abdulla Ahmed Ibrahim Alobeidli', 'MRI', None),
        ('19.08.2026', 'TVIP01019555', 'Simi Aruldhas', 'US PREGNANT', None),
        ('19.08.2026', 'TVIP01013011', 'Maryam Imtiaz', 'US PREGNANT', None),
        ('22.08.2026', '503841100', 'Saif Obaid Saif Alwaly Alkindi', 'MRI', None),
        ('23.08.2026', '509322423', 'Khuloud Taleb Mohammed Almemari', 'MRI', None),
        ('23.08.2026', 'TVIP01019927', 'Irudaya Ancy', 'US PREGNANT', None),
        ('24.08.2026', '507631090', 'Sabha Ali Obaid Ali Alazeezi', 'MRI', None),
        ('26.08.2026', 'TVIP01020441', 'Israt Jahan', 'US PREGNANT', None),
        ('26.08.2026', 'TVIP01020489', 'Ebtissam Abdelrahmin', 'US PREGNANT', None),
        ('27.08.2026', '504445500', 'Sultan Amhi Humaid Amhi Almansoori', 'MRI', None),
        ('29.08.2026', '784-1996-2778384-0', 'Muhammad Tahir Rab Nawaz', 'MRI', None),
        ('29.08.2026', '507831138', 'Mariam Hamad Rashed Alnuaimi', 'MRI', None),
        ('30.08.2026', '784-1986-5915314-6', 'Usankutty Na Tukallu', 'MRI', None),
        ('30.08.2026', '507532203', 'Fatima Saeed Abdulrahman Alkaabi', 'MRI', None),
        ('30.08.2026', 'TVIP01020965', 'Wesam Ahmed', 'US PREGNANT', None),
        ('30.08.2026', 'TVIP01020834', 'Ajna Nizar Nizar S J', 'US PREGNANT', None),
    ],
    # From Faiz_Patient_Data_September-2026 (no bill amounts in source)
    "Sep-2026": [
        # Spectrum referrals Sep 2026 sheet (total 11,053): not in the September-2026 file
        ('11.09.2026', '784-1998-1902827-7', 'MUHAMMED FAYYAS PUTHALATHTHAZHE', 'MRI', 782,
         'From Spectrum referrals Sep 2026 list (MRI 782).'),
        ('19.09.2026', '784-1998-6298134-9', 'SAJJAD KHAN MASOOM KHAN', 'CT', 459,
         'From Spectrum referrals Sep 2026 list (CT 459).'),
        ('01.09.2026', 'TVIP01021143', 'Shabbir Ahmad Nasar Ul Din', 'CT SCAN', None),
        ('02.09.2026', 'TVIP01014023', 'Supriya Karapu Laxminarayana Puli', 'US PREGNANT', None),
        ('02.09.2026', 'TVIP01021249', 'Sumaira Naz Usman Rashid', 'US PREGNANT', None),
        ('02.09.2026', 'TVIP01015398', 'Ameena Padinjarevattatheput Hukkas', 'US PREGNANT', None),
        ('03.09.2026', 'TVIP01021417', 'Shahala Mol Vellarama', 'US PREGNANT', None),
        ('03.09.2026', 'TVIP01013116', 'Fathima Risvana Madathil Abdul Rasak', 'US PREGNANT', None),
        ('03.09.2026', 'TVIP01014947', 'Mercy Kpeta', 'US PREGNANT', None),
        ('04.09.2026', '1013143', 'Jasna Asharaf Kunhayi', 'US PREGNANT', None),
        ('05.09.2026', 'TVIP01021581', 'Reem Ghasan Morshed', 'US PREGNANT', None),
        ('06.09.2026', 'TVIP00854813', 'Laila Rehman Abdul Rehman', 'US PREGNANT', None),
        ('06.09.2026', 'TVIP01021758', 'Shaikha Ali Thani Ali Alshamsi', 'MRI CRV', None),
        ('07.09.2026', 'TVIP01012534', 'Nadal Abdelelah Siddig Elzain', 'US PREGNANT', None),
        ('08.09.2026', 'TVIP01021984', 'Sobia Rashid Muhammad Rashid', 'US PREGNANT', None),
        ('09.09.2026', 'TVIP01022197', 'Wajid Ali Piao Gul', 'MRI LUMBR', None),
        ('12.09.2026', 'TVIP01022461', 'Ameera Haroon Haroon', 'US PREGNANT', None),
        ('12.09.2026', 'TVIP01022494', 'Musanif Shah Abdullah Shah', 'MRI ARM', None),
        ('12.09.2026', 'TVIP00402597', 'Fatima Salama Alkatherei', 'MRI CRV', None),
        ('13.09.2026', 'TVIP01022562', 'Sumaiya Mohammed Yasir Hamza', 'US PREGNANT', None),
        ('13.09.2026', 'TVIP01013012', 'Asniya Valiyaveedu Abdul Kareem Abdul', 'US PREGNANT', None),
        ('13.09.2026', 'TVIP01022522', 'Haider Khan Muhammad Gul', 'MRI LMBR', None),
        ('14.09.2026', 'TVIP01022788', 'Khizar Hayat Qamar Abbas', 'CT SCAN', None),
        ('14.09.2026', 'TVIP00983134', 'Enayat Ullah Gulab Din Marwat', 'MRI LUMBR', None),
        ('14.09.2026', 'TVIP00965236', 'Shahid Zainudheen Zainudheen Kakkadavan Parammal', 'CT MAX', None),
        ('15.09.2026', 'TVIP01013619', 'Uzma Mustaqeem Mohd Mustaqeem', 'US PREGNANT', None),
        ('15.09.2026', 'TVIP01022844', 'Muhammad Asif Mir Kazim Mehmood', 'CT MAX', None),
        ('15.09.2026', 'TVIP01022861', 'Nasser Mohammed Khalfan Al Neyadi', 'MRI B SHOULDER', None),
        ('16.09.2026', 'TVIP01023036', 'Ranjana Majhi', 'US PREGNANT', None),
        ('16.09.2026', 'TVIP01023039', 'Shamima Haque Nishi', 'US PREGNANT', None),
        ('17.09.2026', 'TVIP01014624', 'Ahsanah Rahman Azizur Rahman', 'US PREGNANT', None),
        ('17.09.2026', 'TVIP01023249', 'Anusha Sandamali Maltunga Arachchile', 'MRI LUMBR', None),
        ('17.09.2026', 'TVIP01023104', 'Amal Abdulla Saad Alshanini', 'MRI KNEE', None),
        ('19.09.2026', 'TVIP01023366', 'Fatema Israt Mohammad Alamgir Alam', 'US PREGNANT', None),
        ('19.09.2026', 'TVIP01023324', 'Ariane Kaye Bucasas Badua', 'US PREGNANT', None),
        ('19.09.2026', 'TVIP01023351', 'Abhishek Gond Narvadeshwar Gond', 'CT SCAN', None),
        ('22.09.2026', 'TVIP01023846', 'Osman Rohani', 'CT SCAN', None),
        ('22.09.2026', 'TVIP01023860', 'Safeer Kunnath Moiou Olavan Kunnath', 'MRI LUMBR', None),
        ('22.09.2026', 'TVIP00851673', 'Muhammad Waseem Ashraf Muhammad', 'MRI LUMBR', None),
        ('23.09.2026', 'TVIP01023924', 'Uzma Siraj Siraj Jamil', 'US PREGNANT', None),
        ('26.09.2026', 'TVIP01024200', 'Aliza Anum Syed Mohammed Zaid Khawja', 'US PREGNANT', None),
        ('26.09.2026', 'TVIP01024211', 'Kala Miah Abo Ddor Ali Ddor', 'CT SCAN', None),
        ('26.09.2026', 'TVIP00970990', 'Alia Huwaiden Thiban Ali Alketbi', 'MRI KNEE', None),
        ('28.09.2026', 'TVIP01023351', 'Abhishek Gond Narvadeshwar Gond', 'MRI HIP WC', None, "Date corrected to 28 Sep per Spectrum Sep 2026 list (user confirmed). Was 27 Sep."),
        ('29.09.2026', 'TVIP00579183', 'Emaan Blaisha Muhammed', 'MRI', None),
        ('30.09.2026', 'TVIP01024887', 'Tilak Bahadur', 'MRI', None),
        ('30.09.2026', 'TVIP01024882', None, 'US RETRO', None, 'Patient name not given in the source file (Faiz_Patient_Data_September-2026).'),
        ('30.09.2026', 'TVIP01023036', 'Ranjana Majhi', 'US PREGNANT', None),
    ],
    # Nov 2026 radiology lists: Tarmeem 2,372 + Spectrum 3,673 + Out-patient 10,241 = 16,286
    "Nov-2026": [
        ('28.11.2026', 'TVIP01032212', 'HASNA AL NUAIMI', 'MRI CRV C-', 795, 'Nov 2026 Tarmeem radiology list.'),
        ('28.11.2026', 'TVIP00023634', 'SALWA SALEM SAEED ABDULLA ALSAEDI', 'MRI CRV C-', 795, 'Nov 2026 Tarmeem radiology list.'),
        ('30.11.2026', 'TVIP01032541', 'WILLESTER PORTUGAL', 'MRI LUMBS', 782, 'Nov 2026 Tarmeem radiology list.'),
        ('08.11.2026', 'TVIP01029803', 'MUFARIQ SHAH ABDULLAH SHAH', 'CT SCAN', 459, 'Nov 2026 Spectrum radiology list.'),
        ('12.11.2026', 'TVIP01030363', 'PRATIGYA KHAKUREL', 'MRI THORACIC', 796, 'Nov 2026 Spectrum radiology list.'),
        ('14.11.2026', 'TVIP01030558', 'MOHSIN ALI MUHAMMAD AKRAM', 'MRI LMBR C-', 782, 'Nov 2026 Spectrum radiology list.'),
        ('27.11.2026', 'TVIP01032167', 'MANPREET SINGH MUKHTAR SINGH', 'MRI', 854, 'Nov 2026 Spectrum radiology list.'),
        ('28.11.2026', 'TVIP00890645', 'SOMON MIAH BADSHA MIAH', 'MRI LMBR C-', 782, 'Nov 2026 Spectrum radiology list.'),
        ('01.11.2026', 'TVIP01020834', 'AJNA NIZAR NIZAR S J', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('01.11.2026', 'TVIP01028708', 'TARANNUM YASMIN', 'US PREGNANT', 390, "Nov 2026 Out-patient radiology list. Name cut off in source ('TARANNUM YASMIN MOHAMMAD ZAHUR AL'): first + second name kept."),
        ('01.11.2026', 'TVIP01028717', 'JAVERIA SARWAR REHAN AKRAM', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('03.11.2026', 'TVIP00168191', 'HUDA ABDULLA SALEH SULTAN ALBLOOSHI', 'US ABD', 290, 'Nov 2026 Out-patient radiology list.'),
        ('03.11.2026', 'TVIP01029200', 'ASMA FAZAL HANAN', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('04.11.2026', 'TVIP01029363', 'ABRARA SULTANA MD MASUDUR RAHMAN', 'US BREAST', 200, 'Nov 2026 Out-patient radiology list.'),
        ('04.11.2026', 'TVIP01002124', 'JANNATUL FERDUS GURA NABI', 'US BREAST', 200, 'Nov 2026 Out-patient radiology list.'),
        ('04.11.2026', 'TVIP00545241', 'FATIMA MOHAMMED SALEM ABDULLA ALDEREI', 'US BREAST (2)', 460, 'Nov 2026 Out-patient radiology list.'),
        ('04.11.2026', 'TVIP01022562', 'SUMAIYA MOHAMMED YASIR HAMZA', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('04.11.2026', 'TVIP01029272', 'ROSINE CHANTAL KENGMO', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('04.11.2026', 'TVIP01029310', 'NISHA MANGAR DEEPAK MANGAR', 'US PREGNANT', 290, 'Nov 2026 Out-patient radiology list.'),
        ('04.11.2026', 'TVIP01029355', 'MUHAMMAD SAIFULLAH MUHAMMAD ANWAR', 'LS, TIBIA (2)', 144, 'Nov 2026 Out-patient radiology list.'),
        ('06.11.2026', 'TVIP01029572', 'FATHIMATH SHEJIYA UKKAMBATTY', 'US PREGNANT', 290, 'Nov 2026 Out-patient radiology list.'),
        ('05.11.2026', 'TVIP01029401', 'JINALYN BITANA BENITO', 'US PREGNANT', 263, 'Nov 2026 Out-patient radiology list.'),
        ('07.11.2026', 'TVIP01029677', 'BLESSING EMMANSON UMOREN', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('11.11.2026', 'TVIP01026493', 'YEASMIN AKTER MD SOFIULLA', 'US PREGNANT', 380, 'Nov 2026 Out-patient radiology list.'),
        ('12.11.2026', 'TVIP01019287', 'AISHA SARWAR KHAN SARWAR KHAN', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('14.11.2026', 'TVIP01023036', 'RANJANA MAJHI', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('15.11.2026', 'TVIP01030775', 'SANDRA CHIRAKKAL RAMACHANDRAN', 'US PREGNANT', 290, 'Nov 2026 Out-patient radiology list.'),
        ('16.11.2026', 'TVIP01030818', 'HONORINE BOH', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('16.11.2026', 'TVIP01030800', 'AHED AYHAM KIWAN', 'US B BREAST (2)', 400, 'Nov 2026 Out-patient radiology list.'),
        ('18.11.2026', 'TVIP01031118', 'SARRA CRIS ROMERO', 'US PREGNANT', 260, 'Nov 2026 Out-patient radiology list.'),
        ('18.11.2026', 'TVIP01031136', 'SAJA TIAWE BAHBOH', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('19.11.2026', 'TVIP01031287', 'LINU CHACKO JOSEPH CHACKO', 'US PREGNANT', 290, 'Nov 2026 Out-patient radiology list.'),
        ('19.11.2026', 'TVIP01028414', 'NASIHA SAFRIN MOHAMED NASAR MOHAMED', 'US PREGNANT', 390, 'Nov 2026 Out-patient radiology list.'),
        ('20.11.2026', 'TVIP01031391', 'FATHIMA LADEEDA PATTUKUTH AKBAR ALI PATTUKUTH', 'US PREGNANT', 263, 'Nov 2026 Out-patient radiology list.'),
        ('21.11.2026', 'TVIP01031542', 'ZAIB UL NISA FIDA HUSSAIN', 'US PREGNANT', 290, 'Nov 2026 Out-patient radiology list.'),
        ('22.11.2026', 'TVIP01031588', 'JASPREET KAUR SANTOKH SINGH', 'US PREGNANT', 263, 'Nov 2026 Out-patient radiology list.'),
        ('27.11.2026', 'TVIP01025358', 'HADYA AHMED HASSAN MOHAMED', 'US PREGNANT', 388, "Nov 2026 Out-patient radiology list. Name cut off in source ('HADYA AHMED HAS'); full name from her Oct-2026 record (same file no.)."),
        ('28.11.2026', 'TVIP01032266', 'LAIBA RAHEEM EHSAN UL HAQ', 'US PREGNANT', 290, 'Nov 2026 Out-patient radiology list.'),
        ('30.11.2026', 'TVIP01018885', 'SEMEENA VARAMBANALUKKAL MUSTAFA', 'US PREGNANT', 310, 'Nov 2026 Out-patient radiology list.'),
    ],
}
BLANK_ROWS = 5


def clean_name(n):
    if not n:
        return None
    parts = n.split()
    if parts[0].lower() in ("mr", "ms", "mrs"):
        parts = parts[1:]
    return " ".join(p.capitalize() for p in parts)


def put(ws, ref, src_cell, value=None):
    c = ws[ref]
    if value is not None:
        c.value = value
    c.font, c.fill, c.border = copy(src_cell.font), copy(src_cell.fill), copy(src_cell.border)
    c.alignment, c.number_format = copy(src_cell.alignment), src_cell.number_format
    return c


def main(path):
    wb = openpyxl.load_workbook(path)
    T = wb["Oct-2026"]  # style template
    # locate the template's radiology total rows by label (rows can shift when Oct gets new entries)
    TC = next(r for r in range(1, T.max_row + 1) if T.cell(r, 4).value == "Total Referrals Count")
    TB = TC + 1
    for sheet, rows in RADIOLOGY.items():
        ws = wb[sheet]
        t = ws.max_row          # existing TOTAL PATIENTS row
        s = t - 1               # teal spacer row
        last = s - 1            # last main-table data row
        month = ws["A2"].value.replace("PATIENT DATA OF ", "")

        # -- widen the main table to the Oct model (A:F, Bill Amount column) --
        for rng in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(rng))
        for r in (1, 2):
            put(ws, f"F{r}", T[f"F{r}"])
        ws.merge_cells("A1:F1"); ws.merge_cells("A2:F2")
        put(ws, "F3", T["F3"], "Bill Amount (AED)")
        for r in range(4, s):
            put(ws, f"F{r}", T["F4"])
        for col in "ABCDEF":
            put(ws, f"{col}{s}", T[f"{col}49"])
        ws.merge_cells(f"A{s}:F{s}")
        for col in "ABCDEF":
            put(ws, f"{col}{t}", T[f"{col}50"])
        ws.merge_cells(f"A{t}:D{t}")
        ws.column_dimensions["F"].width = T.column_dimensions["F"].width

        b = t + 1  # TOTAL BILL AMOUNT row
        for col in "ABCDEF":
            put(ws, f"{col}{b}", T[f"{col}51"])
        ws[f"A{b}"] = f"TOTAL BILL AMOUNT (AED) - {month}"
        ws[f"F{b}"] = f"=SUM(F4:F{last})"
        ws.merge_cells(f"A{b}:E{b}")
        ws.row_dimensions[b].height = T.row_dimensions[51].height

        # -- radiology section --
        cp, cb = b + 2, b + 3                 # combined rows
        title, hdr = cb + 2, cb + 3
        data = sorted(rows, key=lambda x: datetime.strptime(x[0], "%d.%m.%Y"))
        n = len(data) or BLANK_ROWS
        first, lastr = hdr + 1, hdr + n
        cnt, bill = lastr + 2, lastr + 3

        for col in "ABCDEF":
            put(ws, f"{col}{title}", T[f"{col}56"])
            put(ws, f"{col}{hdr}", T[f"{col}57"], T[f"{col}57"].value)
        ws[f"A{title}"] = "RADIOLOGY DATA - OUT PATIENTS"
        ws.merge_cells(f"A{title}:F{title}")
        ws.row_dimensions[title].height = T.row_dimensions[56].height
        ws.row_dimensions[hdr].height = T.row_dimensions[57].height

        for i in range(n):
            r = first + i
            for col in "ABCDEF":
                put(ws, f"{col}{r}", T[f"{col}58"])
            ws.row_dimensions[r].height = T.row_dimensions[58].height
            if not data:
                continue
            d, fno, name, exam, amt, *note = data[i]
            ws[f"A{r}"] = i + 1
            ws[f"B{r}"] = datetime.strptime(d, "%d.%m.%Y")
            ws[f"C{r}"] = fno
            ws[f"D{r}"] = clean_name(name)
            ws[f"E{r}"] = exam
            ws[f"F{r}"] = amt
            if note:
                ws[f"B{r}" if d.startswith("31.12") else f"D{r}"].comment = Comment(note[0], "Claude")

        put(ws, f"D{cnt}", T[f"D{TC}"], "Total Referrals Count")
        put(ws, f"E{cnt}", T[f"E{TC}"], f"=COUNTA(C{first}:C{lastr})")
        put(ws, f"D{bill}", T[f"D{TB}"], "Total Bill Amount")
        put(ws, f"E{bill}", T[f"E{TB}"])
        put(ws, f"F{bill}", T[f"F{TB}"], f"=SUM(F{first}:F{lastr})")
        ws.merge_cells(f"D{bill}:E{bill}")
        for r in (cnt, bill):
            ws.row_dimensions[r].height = T.row_dimensions[TC].height

        for col in "ABCDEF":
            put(ws, f"{col}{cp}", T[f"{col}53"])
            put(ws, f"{col}{cb}", T[f"{col}54"])
        ws[f"A{cp}"] = "COMBINED TOTAL PATIENTS / REFERRALS"
        ws[f"E{cp}"] = f"=E{t}+E{cnt}"
        ws[f"A{cb}"] = "COMBINED TOTAL BILL AMOUNT (AED)"
        ws[f"F{cb}"] = f"=F{b}+F{bill}"
        ws.merge_cells(f"A{cp}:D{cp}"); ws.merge_cells(f"A{cb}:E{cb}")
        for r in (cp, cb):
            ws.row_dimensions[r].height = T.row_dimensions[53].height
        print(sheet, "referrals", len(data), "rows", t, "->", bill)

    # -- Summary: Patients Bill (D), Radiology Referrals (E), Radiology Bill (F),
    #    Total Count (G = C + E), Total Revenue (H = D + F) --
    S = wb["Summary"]
    for rng in list(S.merged_cells.ranges):
        S.unmerge_cells(str(rng))
    for r in (1, 2):
        for col in "DEFGH":
            put(S, f"{col}{r}", S[f"C{r}"])
    put(S, "D3", S["C3"], "Patients Bill (AED)")
    put(S, "E3", S["C3"], "Radiology Referrals")
    put(S, "F3", S["C3"], "Radiology Bill (AED)")
    put(S, "G3", S["C3"], "Total Count (Patients + Referrals)")
    put(S, "H3", S["C3"], "Total Revenue (AED)")
    for i, sheet in enumerate(wb.sheetnames[1:]):
        r = 4 + i
        ws = wb[sheet]
        bill_row = next(x for x in range(4, ws.max_row + 1)
                        if str(ws[f"A{x}"].value or "").startswith("TOTAL BILL AMOUNT"))
        cnt_row = next(x for x in range(ws.max_row, 3, -1) if ws[f"D{x}"].value == "Total Referrals Count")
        put(S, f"D{r}", S[f"C{r}"], f"='{sheet}'!F{bill_row}").number_format = "#,##0.00"
        put(S, f"E{r}", S[f"C{r}"], f"='{sheet}'!E{cnt_row}")
        put(S, f"F{r}", S[f"C{r}"], f"='{sheet}'!F{cnt_row + 1}").number_format = "#,##0.00"
        put(S, f"G{r}", S[f"C{r}"], f"=C{r}+E{r}")
        put(S, f"H{r}", S[f"C{r}"], f"=D{r}+F{r}").number_format = "#,##0.00"
    last = 3 + len(wb.sheetnames[1:])          # last month row
    sp, tot, note = last + 1, last + 2, last + 4  # spacer, grand total, note
    for col in "DEFGH":
        put(S, f"{col}{sp}", S[f"C{sp}"])
    for col, fmt in zip("DEFGH", ("#,##0.00", None, "#,##0.00", None, "#,##0.00")):
        c = put(S, f"{col}{tot}", S[f"C{tot}"], f"=SUM({col}4:{col}{last})")
        if fmt:
            c.number_format = fmt
    for ref in ("A1:H1", "A2:H2", f"A{sp}:H{sp}", f"A{tot}:B{tot}", f"A{note}:H{note}"):
        S.merge_cells(ref)
    S.row_dimensions[3].height = 45  # room for the wrapped column headings
    S.column_dimensions["B"].width = 20
    for col in "CDEFGH":
        S.column_dimensions[col].width = 18
    S[f"A{note}"] = (S[f"A{note}"].value.rstrip(".") + ". Radiology referrals: from the Spectrum Center "
                "referral sheets / radiology screenshots; Aug & Sep 2026 from the August/September-2026 files; Jul 2026 from the faz1_1 radiology sheet.")
    S.row_dimensions[note].height = 45

    wb.save(path)


if __name__ == "__main__":
    main(sys.argv[1])
