# Oktató bérkalkulátor

Ezt a projektet *Tóth Álmos* készítette. Ebben a programban egy exportált excel fájlból készít formázott, havi elszámolólapot a kiválasztott oktató megtartott óráiról.

## Követelmények

* **.NET SDK** (10.0 vagy újabb)
* **ClosedXML** NuGet csomag

## Használat

1. Indítsd el a programot
2. Add meg a bemeneti Excel fájl nevét (pl. `Megtartott_órák_export_MINTA.xlsx`)
3. Add meg a kiválasztott tanár teljes nevét
4. Add meg az óradíjat (Ft/óra)

A program automatikusan elmenti az elkészült fájlt `Elszamololap_<Teljes_név>.xlsx` néven.

## Bemeneti fájl elvárt oszlopai

A program az első munkalap első sorát fejlécként átugorja, és csak a **K** oszlopban "Megtartott óra" státuszú sorokat dolgozza fel:

| Oszlop | Tartalom |
| :--- | :--- |
| **A** | Dátum |
| **E** | Oktató neve |
| **H** | Osztály / csoport |
| **I** | Tantárgy (téma) |
| **K** | Óra állapota (`"Megtartott óra"`) |

## Kimeneti fájl (`BR` munkalap)

* **Fejléc:** Intézményi adatok, dinamikus év és hónap a tanár első órája alapján.
* **Táblázat:** Formázott fejléc, órák osztály, tantárgy és dátum szerinti csoportosításban.
* **Összegzés:** Excel `SUM` képlet az összes óraszámhoz, valamint képlettel számolt bruttó összeg (`#,##0 Ft`).
* **Aláírás:** Igazgatói aláírásblokk a táblázat alatt.

## Használati példa
* A felhasználó inputját *döntött* szöveggel jelölöm

```
-----------
Üdvözöllek!
-----------

Az olvasandó fájl teljes neve: *Megtartott_órák_export_MINTA.xlsx*
A gép gondolkodik...

Sikeres beolvasás!

Egy kiválasztott tanár teljes neve: *Alma Anna*
Óradíj (Ft/óra): *4000*

A fájlt elmentettük Elszamololap_Alma_Anna.xlsx néven, a programot bezárhatja.***
```