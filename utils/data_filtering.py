import os

import pandas as pd

def department_filtering(input_file_path, output_file_path, date_input):
    # Loading Excel
    df = pd.read_excel(input_file_path, engine='openpyxl', sheet_name=date_input)

    df['Description'] = df['Description'].fillna('').astype(str).str.strip()

    unique_departments = df['Description'].unique()

    unique_departments_sorted = sorted(unique_departments)

    # Full mapping: messy department names -> official department names
    department_mapping = {
        # Amaliyot
        'Amaliyot': 'Amaliyot departamenti',
        'Amaliyot dep': 'Amaliyot departamenti',
        'Amaliyot dep-ti': 'Amaliyot departamenti',
        'Amaliyot departamenti': 'Amaliyot departamenti',
        'amaliyot dep': 'Amaliyot departamenti',
        'amaliyot departamenti': 'Amaliyot departamenti',

        # Apparat
        'Apparat': 'Ijro Apparati departamenti',
        'Ijro Apparati': 'Ijro Apparati departamenti',
        'Ijro apparati': 'Ijro Apparati departamenti',
        'Ijro apparati rahbari': 'Ijro Apparati departamenti',
        'Ijrochilik intizomini nazorat qilish boshqarmasi': 'Ijro Apparati departamenti',
        'ijro apparati': 'Ijro Apparati departamenti',
        'MB ijro apparati': 'Ijro Apparati departamenti',
        'murojaatlar': 'Ijro Apparati departamenti',
        'paneldagi murojaatlarni qabul qilish': 'Ijro Apparati departamenti',
        'Ijro Apparati departmenti': 'Ijro Apparati departamenti',

        # Axborot texnologiyalari / IT
        'Axborort texnologiyalari departamenti': 'Axborot texnologiyalari departamenti',
        'IT': 'Axborot texnologiyalari departamenti',
        'IT dep': 'Axborot texnologiyalari departamenti',
        'IT departament': 'Axborot texnologiyalari departamenti',
        'IT departamenti': 'Axborot texnologiyalari departamenti',
        'IT department': 'Axborot texnologiyalari departamenti',
        'it dep': 'Axborot texnologiyalari departamenti',
        'it departament': 'Axborot texnologiyalari departamenti',
        'it department office litsenziyalari uchun mailbox': 'Axborot texnologiyalari departamenti',
        'Axborort texnologiyalar departamenti': 'Axborot texnologiyalari departamenti',
        'Axborot texnologiyalar departamenti': 'Axborot texnologiyalari departamenti',


        # Bank xizmatlari
        'Bank xizmatlari': 'Moliyaviy xizmatlar isteʼmolchilarining huquqlarini himoya qilish xizmati departamenti',
        'Bank xizmatlari istemolchilarining huquqlarini himoya qilish': 'Moliyaviy xizmatlar isteʼmolchilarining huquqlarini himoya qilish xizmati departamenti',
        'Moliyaviy xizmatlar iste?molchilarining huquqlarini himoya qilish xizmati': 'Moliyaviy xizmatlar isteʼmolchilarining huquqlarini himoya qilish xizmati departamenti',
        'Xizmat': 'Moliyaviy xizmatlar isteʼmolchilarining huquqlarini himoya qilish xizmati departamenti',
        'xizmat': 'Moliyaviy xizmatlar isteʼmolchilarining huquqlarini himoya qilish xizmati departamenti',

        'Banklarni prudensial nazorati departamenti': 'Banklarni prudensial nazorati departamenti',
        'Banklarni prudentsial nazorati departamenti': 'Banklarni prudensial nazorati departamenti',
        'Prudensial nazorat dep': 'Banklarni prudensial nazorati departamenti',
        'Prudentsial nazorat': 'Banklarni prudensial nazorati departamenti',
        'Prudentsial nazorat dep': 'Banklarni prudensial nazorati departamenti',
        'Prudentsial  nazorat': 'Banklarni prudensial nazorati departamenti',
        'prudentsial dep': 'Banklarni prudensial nazorati departamenti',

        # Buhgalteriya
        'Buhg dep': 'Buxgalteriya hisobi va hisoboti departamenti',
        'Buhgalteriya': 'Buxgalteriya hisobi va hisoboti departamenti',
        'Buhgalteriya dep': 'Buxgalteriya hisobi va hisoboti departamenti',
        'Buxg dep': 'Buxgalteriya hisobi va hisoboti departamenti',
        'Buxgalteriya': 'Buxgalteriya hisobi va hisoboti departamenti',
        'Buxgalteriya dep': 'Buxgalteriya hisobi va hisoboti departamenti',
        'Buxgalteriya hisobi va hisoboti departamenti': 'Buxgalteriya hisobi va hisoboti departamenti',
        'buhg dep': 'Buxgalteriya hisobi va hisoboti departamenti',
        'buxgalteriya departamenti': 'Buxgalteriya hisobi va hisoboti departamenti',

        # CERT
        'CERT CBU': 'CERT-CBU',
        'cert cbu': 'CERT-CBU',
        'certcbu': 'CERT-CBU',

        # DBZI /
        'DBZI': 'Xavfsizlik departamenti',
        'dbzi': 'Xavfsizlik departamenti',
        'Dbzi': 'Xavfsizlik departamenti',
        'Xavfsizlik': 'Xavfsizlik departamenti',

        # Dragmet
        'Dragmet': 'Qimmatbaho metallarni saqlash va ular bilan ishlash xizmati departamenti',
        'dragmet': 'Qimmatbaho metallarni saqlash va ular bilan ishlash xizmati departamenti',
        'Qimmatbaho metallarni saqlash va ular bilan ishlash xizmati': 'Qimmatbaho metallarni saqlash va ular bilan ishlash xizmati departamenti',

        'inspeksiya': 'Inspeksiya departamenti',
        'Inspeksiya': 'Inspeksiya departamenti',
        'inspeksiya dep': 'Inspeksiya departamenti',
        'Inspeksiya departament direktori': 'Inspeksiya departamenti',
        'Inspeksiya dep': 'Inspeksiya departamenti',
        'inspeksiya departamenti': 'Inspeksiya departamenti',

        'ichki audit': 'Ichki audit departamenti',
        'ichki audit dep': 'Ichki audit departamenti',
        'Ichki audit departamenti Operatsion, moliyaviy va IT audit boshqarmasi': 'Ichki audit departamenti',
        'Ichki audit departamenti Xatarlarni boshqarish tizimini rivojlantirish boshqarmasi': 'Ichki audit departamenti',

        'Hududlarni ijtimoiy iqtisodiy rivojlantirish departamenti': 'Hududlarni ijtimoiy-iqtisodiy rivojlantirish borasida tijorat banklari foliyatini monitoring qilish departamenti',
        'Hudud': 'Hududlarni ijtimoiy-iqtisodiy rivojlantirish borasida tijorat banklari foliyatini monitoring qilish departamenti',
        'Hududlar': 'Hududlarni ijtimoiy-iqtisodiy rivojlantirish borasida tijorat banklari foliyatini monitoring qilish departamenti',
        'hududlar': 'Hududlarni ijtimoiy-iqtisodiy rivojlantirish borasida tijorat banklari foliyatini monitoring qilish departamenti',
        'ududlarni ijtimoiy-iqtisodiy rivojlantirish borasida tijorat banklari foliyatini monitoring qilish departamenti': 'Hududlarni ijtimoiy-iqtisodiy rivojlantirish borasida tijorat banklari foliyatini monitoring qilish departamenti',


        'inson resurslarini boshqarish dep': 'Inson resurslarini boshqarish departamenti',
        'Inson resurslarini boshqarish dep': 'Inson resurslarini boshqarish departamenti',
        'inson resurslarini boshqarish dep bd06edGq5': 'Inson resurslarini boshqarish departamenti',
        'inson resurslarini boshqarish departamenti': 'Inson resurslarini boshqarish departamenti',
        'Inson resurslarini boshqarish departamenti': 'Inson resurslarini boshqarish departamenti',
        'kadr': 'Inson resurslarini boshqarish departamenti',
        'Kadr dep': 'Inson resurslarini boshqarish departamenti',
        'kadr dep': 'Inson resurslarini boshqarish departamenti',
        'Kadrlar bilan ishlash': 'Inson resurslarini boshqarish departamenti',
        'Kadr': 'Inson resurslarini boshqarish departamenti',

        'yuridik dep': 'Yuridik departamenti',
        'Yurist': 'Yuridik departamenti',

        'valutani tartibga solish va tulov balansi dep': "Valyutani tartibga solish va to'lov balansi departamenti",
        'Valyuta va tulov balansi': "Valyutani tartibga solish va to'lov balansi departamenti",
        'valyutani tartibga solish dep': "Valyutani tartibga solish va to'lov balansi departamenti",
        "valyutani tartibga solish va to'lov balansi dep": "Valyutani tartibga solish va to'lov balansi departamenti",
        'Valyutani tartibga solish va tolov balansi departamenti': "Valyutani tartibga solish va to'lov balansi departamenti",
        'valyutniy department office litsenziyalari uchun mailbox': "Valyutani tartibga solish va to'lov balansi departamenti",
        'Valyutani tartibga solish va to‘lov balansi departamenti': "Valyutani tartibga solish va to'lov balansi departamenti",

        'Pul kredit siyosati dep': 'Pul-kredit siyosati departamenti',
        'pul-kredit dep': 'Pul-kredit siyosati departamenti',
        'pul-kredit siyosati dep': 'Pul-kredit siyosati departamenti',
        'Pul-kredit siyosati departamenti': 'Pul-kredit siyosati departamenti',
        'pul kredit siyosat dep': 'Pul-kredit siyosati departamenti',
        'pul kredit': 'Pul-kredit siyosati departamenti',
        'pil kredit siyosati dep': 'Pul-kredit siyosati departamenti',
        'Pul kredit': 'Pul-kredit siyosati departamenti',
        'pul kredit dep': 'Pul-kredit siyosati departamenti',
        'Pul kredit siyosati': 'Pul-kredit siyosati departamenti',
        'pul kredit siyosati dep': 'Pul-kredit siyosati departamenti',
        'pul kredit siyosati': 'Pul-kredit siyosati departamenti',

        'Jamoatchilik bilan aloqalar va kommunikasion siyosat departament': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',
        'jamoatchilik dep': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',
        'PR dep': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',
        'PR departament': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',
        'pr dep': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',
        'pr group': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',
        'PR group': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',
        'PR secretary': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',
        'Pr dep': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',
        'PR department': 'Jamoatchilik bilan aloqalar va kommunikasion siyosat departamenti',

        "Mamuriy ishlar dep": "Ma'muriy ishlar bo'yicha departamenti",
        'ishlar boshq': "Ma'muriy ishlar bo'yicha departamenti",
        'ishlar boshqar': "Ma'muriy ishlar bo'yicha departamenti",
        'Ishlar Boshqarmasi': "Ma'muriy ishlar bo'yicha departamenti",
        'Kutubxona': "Ma'muriy ishlar bo'yicha departamenti",
        'Ishlar boshqarmasi': "Ma'muriy ishlar bo'yicha departamenti",
        'Muzey': "Ma'muriy ishlar bo'yicha departamenti",

        'Fin momitoring': 'Moliaviy monitoring departamenti',
        'fin monitoring': 'Moliaviy monitoring departamenti',
        'NIKI': 'Moliaviy monitoring departamenti',
        'Moliyaviy Monitoring': 'Moliaviy monitoring departamenti',
        'moliyaviy monitoring': 'Moliaviy monitoring departamenti',
        'moliyaviy monitoring dep': 'Moliaviy monitoring departamenti',
        'Moliyaviy monitoring departamenti': 'Moliaviy monitoring departamenti',

        'komp nazorat': 'Komplaens-nazorat xizmati departamenti',
        'komp nazorat dep': 'Komplaens-nazorat xizmati departamenti',
        'komplaens nazorat': 'Komplaens-nazorat xizmati departamenti',
        'komplaens nazorat dep': 'Komplaens-nazorat xizmati departamenti',
        'Komplaens-nazorat': 'Komplaens-nazorat xizmati departamenti',
        'Komplaens-nazorat departamenti': 'Komplaens-nazorat xizmati departamenti',
        'Komplains nazorat': 'Komplaens-nazorat xizmati departamenti',
        'Komplayns-nazorat': 'Komplaens-nazorat xizmati departamenti',
        'Komplaens nazorat': 'Komplaens-nazorat xizmati departamenti',

        'Litsenizyalash va ruxsat berish tartiboti departamenti': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'Licenz dep': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'Licenziya': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'Lisenziya': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'listsenziyalash dep': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'litcenziyalash dep': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'Litsenziyalash dep': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'litsenziyalash dep': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'Litsenziyalash': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'Litsensiyalash va ruxsat berish dep': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'litsenziylash dep': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'Lizenziya va ommaboplik': 'Litsenziyalash va ruxsat berish tartiboti departamenti',
        'litsenziyalash va ruxsat berish dep': 'Litsenziyalash va ruxsat berish tartiboti departamenti',

        'Loyihalar': "Loyihalar, jarayonlar va ma'lumotlarni boshqarish departamenti",
        'loyihalar departamenti': "Loyihalar, jarayonlar va ma'lumotlarni boshqarish departamenti",
        'Loyihalar va jarayonlarni boshqarish xizmati': "Loyihalar, jarayonlar va ma'lumotlarni boshqarish departamenti",
        'loyixalar departamenti': "Loyihalar, jarayonlar va ma'lumotlarni boshqarish departamenti",
        'suptech': "Loyihalar, jarayonlar va ma'lumotlarni boshqarish departamenti",
        'SUPTECH': "Loyihalar, jarayonlar va ma'lumotlarni boshqarish departamenti",

        'moliyaviy savodxonlik': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',
        'Moliyaviy savodxonlik': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',
        'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',
        'moliyaviy savodxonlikni oshirish dep': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',
        'finlit': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',
        'finlit dep': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',
        'fingram dep': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',
        'fingram': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',
        'Fingram dep': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',
        'fin gram': 'Moliyaviy savodxonlik va ommaboplikni oshirish departamenti',

        'tadbirkorlar': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        'Tadbirkorlar': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        'tadbirkorlar dep': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        'Tadbirkorlik departamenti': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        'Tadbirkorlik subektlarni': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        'Tadbirkorlikni qo?llab-qo?vvatlash va aholi bandligini': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        'Tadbirkorlikni qo?llab-qo?vvatlash va aholi bandligini ta?minlash departamenti': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        'Tadbirkorlik dep': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        'tadbirkorlik dep': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        'tadbirkorlik': "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        "Tadbirkorlikni qo'llab-qo'vatlash va aholi bandligini ta'minlash departamenti": "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        "Tadbirkorlikni qo'llab-qo'vvatlash va aholi bandligini ta'minlash departamenti": "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",
        "Tadbirkorlikni qo'llab-quvvatlash va aholi bandligini ta'minlash departamenti":  "Tadbirkorlik subektlarini moliyaviy qo'llab quvvatlash bo'yicha tijorat banklari faoliyatini monitoring qilish departamenti",

        'tartibga solish met': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'Tartibga solish met dep': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'tartibga solish met dep': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'tartibga solish metod': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'Tartibga solish metodologiyasi': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'tartibga solish metodologiyasi': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'Tatrtibga solish met': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'Metod dep-t': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'metodologiya': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'Metodologiya dep': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'kredit tashkilotlari met': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'kredit tashkilotlari metodologiyasi': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'kredit tashskilotlarini tartibga solish met': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'Kredit tashkilotlari faoliyatini tartibga solish metodologiyasi': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',
        'kredit tash met dep': 'Kredit tashkilotalri faoliyatini tartibga solish metodologiyasi departamenti',

        'micfin': 'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish va nazorat qilish departamenti',
        'micfin dep': 'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish va nazorat qilish departamenti',
        'Micromoliya': 'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish va nazorat qilish departamenti',
        'micromoliya': 'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish va nazorat qilish departamenti',
        'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish': 'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish va nazorat qilish departamenti',
        'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish departamenti': 'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish va nazorat qilish departamenti',
        'mikromoliya dep': 'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish va nazorat qilish departamenti',
        'mikromoliya departamenti': 'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish va nazorat qilish departamenti',
        'Mikromoliyaviy xizmatlar bozorini tahlil qilish departamenti': 'Mikromoliya bozori ishtirokchilari faoliyatini muvofiqlashtirish va nazorat qilish departamenti',

        'Moliya iqtisod departamenti direktori': 'Moliya-iqtisod departamenti',
        'Moliya-iqtisod dep': 'Moliya-iqtisod departamenti',
        'moliya-iqtisod dep': 'Moliya-iqtisod departamenti',
        'Moliya-Iqtisod departamenti': 'Moliya-iqtisod departamenti',
        'Moliya dep': 'Moliya-iqtisod departamenti',
        'Marketing': 'Moliya-iqtisod departamenti',
        "Moliya departamenti marketing bo'limi": 'Moliya-iqtisod departamenti',
        'moliya dep': 'Moliya-iqtisod departamenti',
        'marketing': 'Moliya-iqtisod departamenti',

        'Moliyaviy barqarorlik': 'Moliyaviy barqarorlik departamenti',
        'moliyaviy barqarorlik': 'Moliyaviy barqarorlik departamenti',
        'moliyaviy barqarorlik dep': 'Moliyaviy barqarorlik departamenti',
        'Moliyaviy barqarorlik departamenti': 'Moliyaviy barqarorlik departamenti',
        'fin st dep': 'Moliyaviy barqarorlik departamenti',
        'fin stab': 'Moliyaviy barqarorlik departamenti',
        'Financil st dep': 'Moliyaviy barqarorlik departamenti',
        'Financial st dep': 'Moliyaviy barqarorlik departamenti',
        'fin stab dep': 'Moliyaviy barqarorlik departamenti',

        'Monetar oper dep': 'Monetar operatsiyalar departamenti',
        'monetar oper dep': 'Monetar operatsiyalar departamenti',
        'Monetar operatsiyalar': 'Monetar operatsiyalar departamenti',
        'monetar operatsiyalar': 'Monetar operatsiyalar departamenti',
        'Monetar operatsiyalar dep': 'Monetar operatsiyalar departamenti',
        'monetar operatsiyalar dep': 'Monetar operatsiyalar departamenti',
        'Monetar operatsiyalar departamenti': 'Monetar operatsiyalar departamenti',

        'Naqd pul': 'Naqd pul muomalasini tashkil etish departamenti',
        'naqd pul': 'Naqd pul muomalasini tashkil etish departamenti',
        'naqd pul dep': 'Naqd pul muomalasini tashkil etish departamenti',
        'Naqd pul muomalasi dep': 'Naqd pul muomalasini tashkil etish departamenti',
        'naqd pul muomalasi dep dir.': 'Naqd pul muomalasini tashkil etish departamenti',
        'Naqd pul muomalasini tashkil etish dep': 'Naqd pul muomalasini tashkil etish departamenti',
        'Naqd pul muomalasini tashkil etish departamenti': 'Naqd pul muomalasini tashkil etish departamenti',

        'stat dep': 'Statistika va tadqiqotlar departamenti',
        'statistika': 'Statistika va tadqiqotlar departamenti',
        'statistika dep': 'Statistika va tadqiqotlar departamenti',
        'Statistika dep': 'Statistika va tadqiqotlar departamenti',
        'statistika va tadqiqotlar': 'Statistika va tadqiqotlar departamenti',
        'Statistika va tadqiqotlar dep': 'Statistika va tadqiqotlar departamenti',
        'Statistika va tadqiqotlar departamenti': 'Statistika va tadqiqotlar departamenti',
        'statistika va tadqiqotlar departamenti': 'Statistika va tadqiqotlar departamenti',

        'prudensial nazorat': 'Banklarni prudensial nazorati departamenti',
        'prudensial nazorat dep': 'Banklarni prudensial nazorati departamenti',
        'prudentsial nazorat dep': 'Banklarni prudensial nazorati departamenti',
        'prudentsil dep': 'Banklarni prudensial nazorati departamenti',
        'prudentsial nazorat': 'Banklarni prudensial nazorati departamenti',
        'prudentsial  nazorat': 'Banklarni prudensial nazorati departamenti',

        "To?lov operatorlari va tashkilotlarni nazorat qilish boshqarmasi": "To'lov tizimlari departamenti",
        "To?lov tizimlari va hisob-kitoblar siyosati boshqarmasi": "To'lov tizimlari departamenti",
        "To?lov xizmatlari bozorini rivojlantirish boshqarmasi": "To'lov tizimlari departamenti",
        "to'lov tizimi department office litsenziyalari uchun mailbox": "To'lov tizimlari departamenti",
        "To'lov tizimlari departamenti": "To'lov tizimlari departamenti",
        "To'lov tizmlari": "To'lov tizimlari departamenti",
        'pay dep': "To'lov tizimlari departamenti",
        'Pay dep': "To'lov tizimlari departamenti",

        'DUMR': 'Xalqaro zaxiralarni boshqarish departamenti',
        'dumr': 'Xalqaro zaxiralarni boshqarish departamenti',
        'mejd rezerv': 'Xalqaro zaxiralarni boshqarish departamenti',
        'Xalqaro zahiralarni boshqarish departamenti': 'Xalqaro zaxiralarni boshqarish departamenti',

        'GRKI': 'Kredit axborotining Davlat reyestrini yuritish departamenti',

        'int dep': 'Xalqaro hamkorlik departamenti',
        'Int dep': 'Xalqaro hamkorlik departamenti',
        'Xalqaro hamkorlik': 'Xalqaro hamkorlik departamenti',
        'xalqaro hamkorlik': 'Xalqaro hamkorlik departamenti',
        'Xalqaro halqaro departamenti': 'Xalqaro hamkorlik departamenti',

        'Moliyaviy texnologiyalar': 'Moliyaviy texnologiyalarni rivojlantirish departamenti',
        'Moliyaviy texnologiyalarni rivojlantirish departamenti Bozor va ekotizimni rivojlantirish boshqarmasi': 'Moliyaviy texnologiyalarni rivojlantirish departamenti',
        'Moliyaviy texnologiyalarni rivojlantirish departamenti Strategiya, siyosat va tartibga solish boshqarmasi': 'Moliyaviy texnologiyalarni rivojlantirish departamenti',

        "dablat tilni o'rgatish xizmati": "Davlat tili, ma’naviyat va yoshlar masalalarini muvofiqlashtirish xizmati departamenti",

        "Safarbarlik ishlari va fuqaro muhofazasi bolimi": "Safarbarlik ishlari va fuqaro muhofazasi bolimi departamenti",

        'Markaziy bank Toshkent viloyati bosh boshqarmas': 'Markaziy bank Toshkent viloyati bosh boshqarmasi',
        'MB Toshkent viloyati bosh boshqarmasi': 'Markaziy bank Toshkent viloyati bosh boshqarmasi',

        'Navoi viloyati Bosh boshqarmasi': 'Navoiy viloyati Bosh boshqarmasi',
        'Navoi viloyati bosh boshqarmasi': 'Navoiy viloyati Bosh boshqarmasi',

        "Jizzax viloyat bosh bosqarma boshlig'i": "Jizzax viloyati Bosh boshqarmasi",
        "Jizzax viloyati Bosh boshqarma boshlig'i o'rinbosari": "Jizzax viloyati Bosh boshqarmasi",
        "Jizzax viloyati Bosh boshqarma Ijro apparati boshlig'i": "Jizzax viloyati Bosh boshqarmasi",

        "Markaziy bank kotibiyati": "Markaziy bank Boshqaruvi kotibiyati",

        "Rais yordamchisi": "Rais Yordamchisi",
        "rahbariyat": "Rahbariyat",
    }

    # Replace all department names at once
    df['Description'] = df['Description'].replace(department_mapping)

    if os.path.exists(output_file_path):
        print('💬 This file already exists, creating a new sheet...')
        # Append new sheet without overwriting the file
        with pd.ExcelWriter(output_file_path, engine='openpyxl', mode='a') as writer:
            if date_input in writer.book.sheetnames:
                # Remove existing sheet to overwrite it if needed
                idx = writer.book.sheetnames.index(date_input)
                std = writer.book.worksheets[idx]
                writer.book.remove(std)
            df.to_excel(writer, index=False, sheet_name=date_input)
    else:
        # Save cleaned Excel/CSV
        df.to_excel(output_file_path, index=False, sheet_name=date_input, engine='openpyxl')

    return True


def names_filtering(input_file_path, output_file_path, date_input):

    # Loading data
    excel_file_reader = pd.read_excel(input_file_path, sheet_name=date_input, engine='openpyxl')

    SURNAME_SUFFIXES = [
        "ov", "ova", "ev", "eva",
        "ovich", "evich",
        "ski", "sky", "skiy",
        "qizi", "kyzy"
    ]

    FATHER_MARKERS = ["o'g'li", "og'li", "o‘g‘li", "ogli", "qizi"]

    # Normalizing
    def normalize(word: str) -> str:
        if not isinstance(word, str):
            return ""
        return (
            word.lower()
            .replace("o‘", "o'")
            .replace("g‘", "g'")
            .replace("ў", "o'")
            .replace("ғ", "g'")
            .strip(" .,;-_")
        )

    #  Detect surname by suffix
    def looks_like_surname(word: str) -> bool:
        w = normalize(word)
        return any(w.endswith(suf) for suf in SURNAME_SUFFIXES)


    def reorder_fullname(fullname: str) -> str:
        if not isinstance(fullname, str):
            return fullname

        parts = fullname.strip().split()
        if len(parts) < 2:
            return fullname

        norm = [normalize(p) for p in parts]

        # =====================================================
        # CASE A → Father name FIRST
        # Example: Abdulhapiz o'g'li Abdulhakimov Azizbek
        # =====================================================
        if len(parts) >= 4 and norm[1] in FATHER_MARKERS:
            father = " ".join(parts[:2])  # [0] + [1]
            surname = parts[-2]
            first = parts[-1]
            return f"{surname} {first} {father}"

        # =====================================================
        # CASE B → Father name in the MIDDLE
        # Example: Ma'ruf Tolib o'g'li Muhammatov
        # =====================================================
        if len(parts) >= 3 and norm[-2] in FATHER_MARKERS:
            surname = parts[-1]
            first = parts[0]
            father = " ".join(parts[1:-1])
            return f"{surname} {first} {father}"

        # =====================================================
        # CASE C → Exactly 2 words (Surname detection)
        # =====================================================
        if len(parts) == 2:
            w1, w2 = parts

            # If second looks like surname → correct order should be surname first
            if looks_like_surname(w2):
                return f"{w2} {w1}"

            # If first looks like surname → already correct
            if looks_like_surname(w1):
                return f"{w1} {w2}"

            return fullname  # leave unchanged

        return fullname

    # Applying fix

    excel_file_reader['FullName'] = excel_file_reader['FullName'].apply(reorder_fullname)

    if os.path.exists(output_file_path):
        print('💬 This file already exists, creating a new sheet...')
        # Append new sheet without overwriting the file
        with pd.ExcelWriter(output_file_path, engine='openpyxl', mode='a') as writer:
            if date_input in writer.book.sheetnames:
                # Remove existing sheet to overwrite it if needed
                idx = writer.book.sheetnames.index(date_input)
                std = writer.book.worksheets[idx]
                writer.book.remove(std)
            excel_file_reader.to_excel(writer, index=False, sheet_name=date_input)
    else:
        # Save cleaned Excel/CSV
        excel_file_reader.to_excel(output_file_path, index=False, sheet_name=date_input, engine='openpyxl')

    print("✅ Full names reordered successfully.")
    print("Saved to:", output_file_path)
    return True


