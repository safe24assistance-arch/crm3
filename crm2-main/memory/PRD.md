# Dolgozó CRM - Product Requirements Document

## Projekt leírás
Toborzás-menedzsment rendszer dolgozók, projektek, pozíciók és próbák kezelésére.

## Tech Stack
- **Backend**: FastAPI + Motor (Async MongoDB)
- **Frontend**: React 18 + Tailwind CSS + shadcn/ui
- **Database**: MongoDB Atlas

## Felhasználói szerepkörök
1. **Admin**: Teljes hozzáférés, projektek/pozíciók/próbák létrehozása
2. **Toborzó**: Csak saját projektekhez és saját dolgozóihoz fér hozzá

## Core Funkciók

### ✅ Implementálva (2026.02.20)

#### 1. Projekt Struktúra
- Projekt alapadatai: Név, Ügyfél/Cégnév, Helyszín, Betanítás helye, Megjegyzések
- Toborzók hozzárendelése projektekhez
- Projekt lezárás/újranyitás

#### 2. Pozíciók (projekten belül)
- Pozíció neve, Létszámigény
- Elvárások: Műszakrend, Tapasztalat, Végzettség/Jogosítvány, Fizikai elvárások
- CRUD műveletek (admin only)

#### 3. Próbák (projekten belül)
- Próba dátum, Megjegyzések
- Dolgozók hozzárendelése próbához
- CRUD műveletek (admin only)

#### 4. Dolgozói Státuszok
- **Globális státusz**: "Feldolgozatlan" (alapértelmezett)
- **Projekt specifikus státusz**: Megfelelt, Nem felelt meg, Dolgozik, Nem vállalja, Nem jelent meg

#### 5. Sötét Mód
- Theme toggle (login + sidebar)
- CSS változók alapú dark/light theme
- localStorage-ban mentett beállítás

#### 6. Excel Import
- 4 lépéses folyamat: Feltöltés → Oszlop hozzárendelés → Beállítások → Eredmény
- Automatikus oszlop felismerés
- Max 1000 sor importálása
- Azonos típus/kategória alkalmazása az összes importált dolgozóra

## API Végpontok

### Projektek
- `GET/POST /api/projects`
- `GET/PUT/DELETE /api/projects/{id}`
- `GET/POST/PUT/DELETE /api/projects/{id}/positions`
- `GET/POST/PUT/DELETE /api/projects/{id}/trials`
- `POST/DELETE /api/projects/{id}/trials/{id}/workers`

### Dolgozók
- `GET/POST /api/workers`
- `GET/PUT/DELETE /api/workers/{id}`
- `POST /api/workers/import/preview`
- `POST /api/workers/import`

## Következő lépések (Backlog)

### P0 - Magas prioritás
- [ ] Dolgozók hozzárendelése pozíciókhoz
- [ ] Próba eredmények követése (megjelent/nem jelent meg státusz)

### P1 - Közepes prioritás
- [ ] Export funkció (Excel/CSV)
- [ ] Keresés és szűrés javítása
- [ ] Mobilbarát nézet finomítása

### P2 - Alacsony prioritás
- [ ] Dashboard statisztikák
- [ ] Email értesítések
- [ ] Jelentések generálása

---
*Utolsó frissítés: 2026.02.20*
