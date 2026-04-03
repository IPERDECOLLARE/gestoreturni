import discord
from discord.ext import commands
import openpyxl
from openpyxl.styles import Font, Alignment
import os
from dotenv import load_dotenv, set_key

# --- 1. CONFIGURAZIONE ---
def ricarica_config():
    load_dotenv(override=True)
    token = os.getenv("TOKEN")
    owner_id = int(os.getenv("ADMIN_PRINCIPALE", 0))
    raw_admins = os.getenv("ADMIN_LISTA", "")
    admin_list = [int(i.strip()) for i in raw_admins.split(",") if i.strip().isdigit()]
    canale_log = int(os.getenv("ID_CANALE_LOG", 0))
    return token, owner_id, admin_list, canale_log

TOKEN, OWNER_ID, _, _ = ricarica_config()
FILE_NAME = "turni_admin.xlsx"
FONT_SCELTO = "Arial"

MAPPA_COLONNE = {
    "00-02": 3, "02-04": 4, "04-06": 5, "06-08": 6, "08-10": 7, "10-12": 8,
    "12-14": 9, "14-16": 10, "16-18": 11, "18-20": 12, "20-22": 13, "22-00": 14
}

# --- 2. SETUP BOT ---
intents = discord.Intents.default()
intents.message_content = True
intents.members = True
bot = commands.Bot(command_prefix=".", intents=intents, help_command=None)

async def invia_notifica(ctx, testo):
    _, _, _, cid = ricarica_config()
    await ctx.send(testo)
    if cid != 0 and ctx.channel.id != cid:
        canale = bot.get_channel(cid)
        if canale: await canale.send(f"📢 **Azione di {ctx.author.mention}:** {testo}")

@bot.event
async def on_ready():
    print(f"====================================")
    print(f"✅ BOT STATUS: ONLINE")
    print(f"🤖 NOME: {bot.user}")
    print(f"✍️ FONT: {FONT_SCELTO}")
    print(f"====================================")
    
    _, _, _, cid = ricarica_config()
    if cid != 0:
        canale = bot.get_channel(cid)
        if canale:
            embed = discord.Embed(
                title="🚀 Bot Gestione Turni Online",
                description=f"Il sistema è operativo.\n**Font standard:** `{FONT_SCELTO}`\n**Comandi:** `.aiuto`, `.turni`",
                color=discord.Color.green()
            )
            await canale.send(embed=embed)

# --- 3. NUOVO COMANDO: .turni (VISUALIZZA TUTTO) ---

@bot.command()
async def turni(ctx):
    """Mostra chi è segnato in ogni turno leggendo l'Excel"""
    _, owner, admins, _ = ricarica_config()
    if ctx.author.id not in [owner] + admins: return
    
    try:
        wb = openpyxl.load_workbook(FILE_NAME)
        sheet = wb.active
        msg = "📅 **RIEPILOGO TURNI ATTUALI**\n\n"
        
        for orario, col in MAPPA_COLONNE.items():
            nomi = []
            for r in range(6, 10):
                val = sheet.cell(row=r, column=col).value
                if val: nomi.append(str(val).strip())
            
            lista_nomi = ", ".join(nomi) if nomi else "_Libero_"
            msg += f"⏰ **{orario}**: {lista_nomi}\n"
        
        wb.close()
        await ctx.send(msg)
    except Exception as e:
        await ctx.send(f"❌ Errore nella lettura dei turni: {e}")

# --- 4. ALTRI COMANDI ---

@bot.command()
async def aiuto(ctx):
    msg = (
        "📖 **GUIDA COMPLETA**\n"
        "🔹 `.turno [Nome] [Orario]` -> Segna turno (Arial)\n"
        "🔹 `.cancella [Nome] [Orario]` -> Rimuovi nome\n"
        "🔹 `.turni` -> **VEDI TUTTI I TURNI** (senza file) 📋\n"
        "🔹 `.pieni` -> Stato occupazione rapido 📊\n"
        "🔹 `.getfile` -> Scarica Excel\n"
        "🔹 `.lista` -> Vedi admin autorizzati\n"
        "👑 **OWNER:** `.admin` / `.removeadmin`"
    )
    await ctx.send(msg)

@bot.command()
async def pieni(ctx):
    _, owner, admins, _ = ricarica_config()
    if ctx.author.id not in [owner] + admins: return
    try:
        wb = openpyxl.load_workbook(FILE_NAME); sheet = wb.active
        report = []
        for orario, col in MAPPA_COLONNE.items():
            occupati = 0
            for r in range(6, 10):
                if sheet.cell(row=r, column=col).value: occupati += 1
            emoji = "🔴" if occupati >= 4 else "🟡" if occupati > 0 else "🟢"
            report.append(f"{emoji} **{orario}**: {occupati}/4")
        wb.close()
        await ctx.send("📊 **OCCUPAZIONE:**\n" + "\n".join(report))
    except Exception as e: await ctx.send(f"❌ Errore Excel: {e}")

@bot.command()
async def lista(ctx):
    _, owner, admins, _ = ricarica_config()
    msg = f"👑 **Owner:** <@{owner}>\n👥 **Admin:** "
    msg += ", ".join([f"<@{a}>" for a in admins]) if admins else "Nessuno"
    await ctx.send(msg)

@bot.command()
async def admin(ctx, user_input: str):
    if ctx.author.id != OWNER_ID: return
    try:
        u_id = int(user_input.replace('<@', '').replace('!', '').replace('>', '').strip())
        _, _, attuali, _ = ricarica_config()
        if u_id not in attuali:
            attuali.append(u_id)
            set_key(".env", "ADMIN_LISTA", ",".join(map(str, attuali)))
            await invia_notifica(ctx, f"✅ <@{u_id}> aggiunto.")
        else: await ctx.send("ℹ️ Già presente.")
    except: await ctx.send("❌ ID non valido.")

@bot.command()
async def removeadmin(ctx, user_input: str):
    if ctx.author.id != OWNER_ID: return
    try:
        u_id = int(user_input.replace('<@', '').replace('!', '').replace('>', '').strip())
        _, _, attuali, _ = ricarica_config()
        if u_id in attuali:
            nuova = [a for a in attuali if a != u_id]
            set_key(".env", "ADMIN_LISTA", ",".join(map(str, nuova)))
            await invia_notifica(ctx, f"🗑️ <@{u_id}> rimosso.")
        else: await ctx.send("❌ Non trovato.")
    except: await ctx.send("❌ ID non valido.")

@bot.command()
async def turno(ctx, nome: str, orario: str):
    _, owner, admins, _ = ricarica_config()
    if ctx.author.id not in [owner] + admins: return
    col = MAPPA_COLONNE.get(orario)
    if not col: return await ctx.send("❌ Orario non valido.")
    try:
        wb = openpyxl.load_workbook(FILE_NAME); sheet = wb.active
        r_lib = None
        for r in range(6, 10):
            val = sheet.cell(row=r, column=col).value
            if val and str(val).strip().lower() == nome.lower():
                wb.close(); return await ctx.send(f"⚠️ {nome} è già presente.")
            if not val and r_lib is None: r_lib = r
        if r_lib:
            c = sheet.cell(row=r_lib, column=col)
            c.value = nome
            c.font = Font(name=FONT_SCELTO, bold=True, size=11)
            c.alignment = Alignment(horizontal='center', vertical='center')
            wb.save(FILE_NAME)
            await invia_notifica(ctx, f"✅ **{nome}** segnato per le **{orario}**.")
        else: await ctx.send(f"🚫 Fascia **{orario}** piena.")
        wb.close()
    except Exception as e: await ctx.send(f"❌ Errore Excel: {e}")

@bot.command()
async def cancella(ctx, nome: str, orario: str):
    _, owner, admins, _ = ricarica_config()
    if ctx.author.id not in [owner] + admins: return
    col = MAPPA_COLONNE.get(orario)
    try:
        wb = openpyxl.load_workbook(FILE_NAME); sheet = wb.active
        trovato = False
        for r in range(6, 10):
            c = sheet.cell(row=r, column=col)
            if c.value and str(c.value).strip().lower() == nome.lower():
                c.value = None; trovato = True; break
        if trovato:
            wb.save(FILE_NAME); await invia_notifica(ctx, f"🗑️ **{nome}** rimosso.")
        else: await ctx.send("❓ Non trovato.")
        wb.close()
    except Exception as e: await ctx.send(f"❌ Errore: {e}")

@bot.command()
async def getfile(ctx):
    _, owner, admins, _ = ricarica_config()
    if ctx.author.id in [owner] + admins:
        if os.path.exists(FILE_NAME): await ctx.send(file=discord.File(FILE_NAME))

bot.run(TOKEN)