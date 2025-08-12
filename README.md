# AI-Powered Budget Tracker (Google Sheets + Apps Script)

Template para clasificar automáticamente transacciones bancarias con IA (OpenAI) y ver un dashboard de presupuesto en Google Sheets.

## ✨ Features
- Importás CSV de tu banco a **Transactions**
- Botón/menú **Classify New Rows**: asigna categorías con IA
- **Fallback** heurístico si la IA falla
- Dashboard con:
  - Ingresos / Gastos / Balance
  - Distribución por categoría
  - % del presupuesto usado vs. `Budgets`
  - Detección simple de gastos recurrentes
- Menú **Debug**: previsualización, forzar heurística, ver último response de IA

## 🗂️ Estructura del repo
```
ai-budget-tracker-gas/
├─ src/
│  ├─ Code.gs               # Apps Script (clasificación + menú + debug)
│  └─ appsscript.json       # Manifest (scopes y timeZone)
├─ .clasp.json.example      # Plantilla de configuración para clasp (completá tu scriptId)
├─ .gitignore
├─ LICENSE
└─ README.md
```

## 🔐 Requisitos
- Cuenta de Google (dueña del Sheet)
- **OpenAI API key** (guardada desde el menú “Set API Key” en la planilla)
- (Opcional) Node.js 18+ si vas a usar **clasp**

## 🚀 Cómo usarlo (rápido)
1. Abrí tu Google Sheet (que ya tiene las hojas `Transactions`, `Categories`, `Budgets`, `Dashboard`).  
2. Extensiones → **Apps Script** → pegá el contenido de `src/Code.gs` y `src/appsscript.json`.  
3. Guardá y volvés al Sheet (F5).  
4. Menú **AI Budget Tracker → Set API Key** (pegá tu `sk-...`).  
5. **Test Connection** → debería responder “OK”.  
6. Cargá tus transacciones en `Transactions` (al menos `Date, Description, Amount, Type`).  
7. Menú **Debug → Preview Classifiable Rows** → te dice cuántas detecta.  
8. **Classify New Rows** → completa `Category AI`, `Subcategory AI`, etc.  
9. Dashboard → “Refresh” si querés forzar el recalculo.

## 🧰 Uso con clasp (sincronizar con Apps Script)
> **clasp** permite editar el código localmente y sincronizarlo con tu proyecto de Apps Script (el que está “atachado” al Sheet).

### Instalar y loguear
```bash
npm i -g @google/clasp
clasp login
```

### Configurar tu `.clasp.json`
1. En Apps Script (del Sheet): **Project Settings** → copia el **Script ID**.  
2. En el repo local:
```bash
cp .clasp.json.example .clasp.json
# Abrí .clasp.json y reemplazá REPLACE_ME por tu Script ID
```

### Pull o Push
- Para **traer** el código del proyecto Apps Script al folder `src/`:
```bash
clasp pull --rootDir src
```
- Para **subir** tu código local a Apps Script:
```bash
clasp push --rootDir src
```

> Consejo: corré `clasp status --rootDir src` antes para ver el diff.

## 🧱 Scopes del manifest
En `src/appsscript.json` están definidos scopes mínimos:
- `spreadsheets.currentonly` — solo la hoja actual
- `script.container.ui` — menú personalizado
- `script.external_request` — llamadas a OpenAI

## 🐞 Troubleshooting
- **App no verificada**: en el cuadro de permisos → “Avanzado” → “Ir a la app (no seguro)”. Para un uso privado alcanza.
- **invalid_scope**: usá el manifest que incluí (no agregues `script.properties`).
- **Classify New Rows no escribe**: Probá **Debug → Show Last AI Response**. Si está vacío, el fallback heurístico igual escribe.
- **Separador de fórmulas**: si ves errores al copiar, en Configuración del documento poné **Ubicación: Estados Unidos** y volvé a abrir.

## 📄 Licencia
MIT — ver `LICENSE`.
