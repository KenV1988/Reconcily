"""
Veebiliides (Streamlit) — Raamatupidamise võrdlustööriist
=========================================================
Kasutab sama loogikat mis pangavordlus_universaalne.py.
Käivitamine kohalikult:
    pip install streamlit openpyxl xlrd
    streamlit run app.py
Avaneb brauseris (http://localhost:8501).

NB! Failid töödeldakse ajutiselt ja kustutatakse kohe pärast aruande loomist.
"""
import os
import tempfile
import streamlit as st
import pangavordlus_universaalne as P

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="Raamatupidamise tööriist", page_icon="📊", layout="centered")
st.title("📊 Raamatupidamise võrdlustööriist")
st.caption("Panga ja pearaamatu võrdlus · Bilanss ja kasumiaruanne · Käibemaks (programm vs EMTA)")


def salvesta_ajutiselt(uploaded):
    """Kirjutab üleslaaditud faili ajutiseks failiks, säilitades laiendi."""
    suffix = os.path.splitext(uploaded.name)[1] or ".csv"
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(uploaded.getbuffer())
    tmp.close()
    return tmp.name


def puhasta(*teed):
    for t in teed:
        try:
            os.remove(t)
        except OSError:
            pass


funktsioon = st.radio(
    "Vali funktsioon:",
    ["Panga ja pearaamatu võrdlus", "Bilanss ja kasumiaruanne",
     "Käibemaks (programm vs EMTA)", "Kulude koondamine (SmartAccounts)"],
    horizontal=True,
)

c1, c2 = st.columns(2)
ettevote_sisend = c1.text_input("Ettevõtte nimi (valikuline)", "")
aasta_sisend = c2.text_input("Aasta (valikuline)", "")

st.divider()

# ---------------------------------------------------------------------------
if funktsioon == "Panga ja pearaamatu võrdlus":
    st.subheader("Panga ja pearaamatu võrdlus")
    pank_f = st.file_uploader("1) Pangaväljavõte (CSV / XLSX)", type=["csv", "xlsx", "xls"], key="pank")
    prog_f = st.file_uploader("2) Pearaamat (CSV / XLSX)", type=["csv", "xlsx", "xls"], key="prog")
    konto = st.text_input("Pangakonto pearaamatus (valikuline, nt 1010 või Swedbank)", "")

    if st.button("Käivita võrdlus", type="primary", disabled=not (pank_f and prog_f)):
        pank_p = prog_p = out = None
        try:
            with st.spinner("Töötlen..."):
                pank_p = salvesta_ajutiselt(pank_f)
                prog_p = salvesta_ajutiselt(prog_f)
                P.ETTEVOTE = ettevote_sisend.strip() or P.tuvasta_ettevote_sisust(prog_p) \
                    or P.tuvasta_ettevote(pank_f.name, prog_f.name)
                P.AASTA = aasta_sisend.strip() or P.tuvasta_aasta(pank_f.name, prog_f.name)
                P.PEARAAMATU_KONTO = konto.strip()

                bank = P.loe_pank(pank_p)
                prog, alg, lopp = P.loe_programm(prog_p)
                P.sobita(bank, prog)
                P.leia_ristviited(bank, prog)
                out = os.path.join(tempfile.gettempdir(),
                                   f"{P.slug(P.ETTEVOTE)}_vastavus_{P.AASTA}.xlsx")
                P.koosta_excel(bank, prog, alg, lopp, out)

                miss = sum(1 for b in bank if not b['matched'] and not b['xref'])
                only = sum(1 for p in prog if not p['matched'] and not p['xref'])
                xr = sum(1 for b in bank if not b['matched'] and b['xref'])
                andmed = open(out, "rb").read()

            st.success(f"Valmis — {P.ETTEVOTE} {P.AASTA}")
            m1, m2, m3 = st.columns(3)
            m1.metric("Programmist puudu", miss)
            m2.metric("Ainult programmis", only)
            m3.metric("Sendivahe-vasted", xr)
            st.download_button("⬇️ Laadi alla Exceli aruanne", andmed,
                               file_name=os.path.basename(out), mime=XLSX_MIME)
        except Exception as e:
            st.error(f"Viga: {e}")
        finally:
            puhasta(pank_p, prog_p, out)

# ---------------------------------------------------------------------------
elif funktsioon == "Bilanss ja kasumiaruanne":
    st.subheader("Bilanss ja kasumiaruanne")
    prog_f = st.file_uploader("Pearaamat kõigi kontodega (CSV / XLSX / XLS)",
                              type=["csv", "xlsx", "xls"], key="led")

    if st.button("Koosta aruanded", type="primary", disabled=not prog_f):
        prog_p = out = None
        try:
            with st.spinner("Töötlen..."):
                prog_p = salvesta_ajutiselt(prog_f)
                P.ETTEVOTE = ettevote_sisend.strip() or P.tuvasta_ettevote_sisust(prog_p) \
                    or P.tuvasta_ettevote(prog_f.name)
                P.AASTA = aasta_sisend.strip() or P.tuvasta_aasta(prog_f.name)
                out = os.path.join(tempfile.gettempdir(),
                                   f"{P.slug(P.ETTEVOTE)}_aruanded_{P.AASTA}.xlsx")
                t, k, kasum, v, koh, ok = P.koosta_aruanded(prog_p, out)
                andmed = open(out, "rb").read()

            st.success(f"Valmis — {P.ETTEVOTE} {P.AASTA}")
            m1, m2, m3 = st.columns(3)
            m1.metric("Äritulud", f"{t:,.2f}")
            m2.metric("Ärikulud", f"{k:,.2f}")
            m3.metric("Aruandeaasta kasum", f"{kasum:,.2f}")
            m1.metric("Varad", f"{v:,.2f}")
            m2.metric("Kohustused", f"{koh:,.2f}")
            m3.metric("Omakapital", f"{ok:,.2f}")
            st.download_button("⬇️ Laadi alla aruanded (Excel)", andmed,
                               file_name=os.path.basename(out), mime=XLSX_MIME)
        except Exception as e:
            st.error(f"Viga: {e}")
        finally:
            puhasta(prog_p, out)

# ---------------------------------------------------------------------------
elif funktsioon == "Käibemaks (programm vs EMTA)":
    st.subheader("Käibemaks — programm vs EMTA")
    st.caption("Leiab parandused (tehtud aasta järgi) ja ebakõlad EMTA deklaratsioonidega.")
    led_f = st.file_uploader("1) Käibemaksu pearaamat — konto 21510 vms (CSV / XLSX)",
                             type=["csv", "xlsx", "xls"], key="kmled")
    emta_f = st.file_uploader("2) EMTA toimingute fail (CSV)",
                              type=["csv", "xlsx", "xls"], key="kmemta")

    if st.button("Võrdle käibemaksu", type="primary", disabled=not (led_f and emta_f)):
        led_p = emta_p = out = None
        try:
            with st.spinner("Töötlen..."):
                led_p = salvesta_ajutiselt(led_f)
                emta_p = salvesta_ajutiselt(emta_f)
                P.ETTEVOTE = ettevote_sisend.strip() or P.tuvasta_ettevote_sisust(led_p) \
                    or P.tuvasta_ettevote(led_f.name)
                if (P.ETTEVOTE.lower() in ('ledger', 'programm', 'emta', 'toimingud', 'aruanne', '')
                        or P.ETTEVOTE.strip().isdigit() or len(P.ETTEVOTE.strip()) < 3):
                    P.ETTEVOTE = 'Ettevõtte nimi'
                P.AASTA = aasta_sisend.strip() or P.tuvasta_aasta(led_f.name, emta_f.name)
                out = os.path.join(tempfile.gettempdir(),
                                   f"{P.slug(P.ETTEVOTE)}_kaibemaks_{P.AASTA}.xlsx")
                n_par, ebak = P.koosta_kaibemaks(led_p, emta_p, out)
                andmed = open(out, "rb").read()

            st.success(f"Valmis — {P.ETTEVOTE}")
            m1, m2 = st.columns(2)
            m1.metric("Parandusi kokku", n_par)
            m2.metric("Lahendamata ebakõlasid", len(ebak))
            if ebak:
                st.write("**Lahendamata ebakõlad (üle 1 €):**")
                st.table({"Periood": [p for p, _ in ebak],
                          "Vahe (€)": [f"{d:+.2f}" for _, d in ebak]})
            st.download_button("⬇️ Laadi alla käibemaksu võrdlus (Excel)", andmed,
                               file_name=os.path.basename(out), mime=XLSX_MIME)
        except Exception as e:
            st.error(f"Viga: {e}")
        finally:
            puhasta(led_p, emta_p, out)

# ---------------------------------------------------------------------------
else:  # Kulude koondamine (SmartAccounts ettevalmistus)
    import calendar
    from collections import Counter
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    st.subheader("Kulude koondamine — koondarvete reeglid")
    st.caption("Lisa otsingusõnu (nt alexela, circle k, maksekeskus). Vali konto + KM. "
               "Näed kohe, mis läheb kuukoondarveteks ja mis jääb üksikuks — enne kui kinnitad.")

    c1, c2 = st.columns(2)
    pank_f = c1.file_uploader("Pangaväljavõte (CSV/XLSX)", type=["csv", "xlsx", "xls"], key="kk_pank")
    prog_f = c2.file_uploader("Pearaamat (CSV/XLSX)", type=["csv", "xlsx", "xls"], key="kk_prog")

    if pank_f and prog_f:
        sig = (pank_f.name, getattr(pank_f, "size", 0), prog_f.name, getattr(prog_f, "size", 0))
        if st.session_state.get("kk_sig") != sig:
            with st.spinner("Sobitan panga ja pearaamatu..."):
                pp = gp = None
                try:
                    pp = salvesta_ajutiselt(pank_f)
                    gp = salvesta_ajutiselt(prog_f)
                    bank = P.loe_pank(pp)
                    prog, _, _ = P.loe_programm(gp)
                    P.sobita(bank, prog)
                    st.session_state.kk_B = [{"d": str(b["date"]), "n": b["name"], "a": b["amt"]}
                                             for b in bank if not b["matched"] and b["dir"] == "OUT"]
                    st.session_state.kk_sig = sig
                    st.session_state.kk_rules = []
                finally:
                    puhasta(pp, gp)

        B = st.session_state.get("kk_B", [])
        st.info(f"Sobitamata kulusid (Grupp B): {len(B)} kannet, "
                f"{sum(x['a'] for x in B):,.2f} €")

        # arvuta koondid + ülejäänud (session_state reeglite põhjal)
        def _viim(kuu):
            y, m = int(kuu[:4]), int(kuu[5:7])
            return f"{calendar.monthrange(y, m)[1]:02d}.{m:02d}.{y}"
        kasutatud, koondid = set(), []
        for r in st.session_state.get("kk_rules", []):
            grp = {}
            for idx, x in enumerate(B):
                if idx in kasutatud:
                    continue
                if r["term"] in x["n"].lower():
                    kasutatud.add(idx)
                    g = grp.setdefault(x["d"][:7], [0, 0.0])
                    g[0] += 1
                    g[1] += x["a"]
            for kuu in sorted(grp):
                koondid.append((_viim(kuu), r["term"], r["konto"], r["km"],
                                round(grp[kuu][1], 2), grp[kuu][0]))
        jaanud = [x for i, x in enumerate(B) if i not in kasutatud]

        # soovituslikud otsingusõnad
        def _term(n):
            n = n.lower()
            for t in ["alexela", "circle k", "olerex", "neste", "orlen", "bolt.eu",
                      "maksekeskus", "apollo kino", "paypal", "airbnb", "lemon gym",
                      "sncf", "pakendikeskus", "tele2", "selver", "rimi", "maxima"]:
                if t in n:
                    return t
            return (n.split() or [""])[0]
        sugg = [t for t, _ in Counter(_term(x["n"]) for x in B).most_common(15) if t]

        st.markdown("**Lisa koondamisreegel:**")
        cc = st.columns([3, 2, 2, 1])
        termin = cc[0].text_input("Otsingusõna", key="kk_term")
        konto = cc[1].selectbox("Kulukonto",
                                ["Kütus", "Transport", "Reklaamikulu", "IT ja tarkvara",
                                 "Teenused", "Majutus/lähetus", "Toitlustus", "Side",
                                 "Makseteenuse tasu", "Muu kulu"], key="kk_konto")
        km = cc[2].selectbox("KM", ["24%", "pöördmaks 0%", "km-vaba"], key="kk_km")
        if cc[3].button("➕ Lisa", use_container_width=True) and termin.strip():
            st.session_state.kk_rules.append(
                {"term": termin.strip().lower(), "konto": konto, "km": km})
            st.rerun()

        if sugg:
            st.caption("Kiirvalik (sagedasemad):")
            chip = st.columns(min(len(sugg), 6))
            for i, s in enumerate(sugg[:6]):
                if chip[i].button(s, key=f"kk_chip_{s}"):
                    st.session_state.kk_rules.append({"term": s, "konto": "Muu kulu", "km": "24%"})
                    st.rerun()

        # --- Sobitamata kulud (koondamata) — fikseeritud keritav nimekiri ---
        st.markdown("**Sobitamata kulud (koondamata) — vali siit otsingusõnad:**")
        termin_cur = (st.session_state.get("kk_term") or "").strip().lower()
        naita = sorted(jaanud, key=lambda z: z["n"].lower())
        if termin_cur:
            vaste = [x for x in naita if termin_cur in x["n"].lower()]
            muu = [x for x in naita if termin_cur not in x["n"].lower()]
            st.caption(f"🔎 '{termin_cur}' vastaks {len(vaste)} kandele "
                       f"({sum(x['a'] for x in vaste):,.2f} €) — vajuta ➕ Lisa, et koondada.")
            naita = vaste + muu
        st.dataframe(
            [{"Kuupäev": x["d"], "Saaja": x["n"], "Summa": round(x["a"], 2)} for x in naita],
            use_container_width=True, hide_index=True, height=320)

        if st.session_state.get("kk_rules"):
            st.markdown("**Aktiivsed reeglid:**")
            for i, r in enumerate(list(st.session_state.kk_rules)):
                rc = st.columns([5, 1])
                rc[0].write(f"• `{r['term']}` → {r['konto']}, {r['km']}")
                if rc[1].button("Eemalda", key=f"kk_rm_{i}"):
                    st.session_state.kk_rules.pop(i)
                    st.rerun()

        st.divider()
        m1, m2, m3 = st.columns(3)
        m1.metric("Tekkivaid koondarveid", len(koondid))
        m2.metric("Koondatud summa", f"{sum(k[4] for k in koondid):,.2f}")
        m3.metric("Üksikuid alles", f"{len(jaanud)}")

        if koondid:
            st.markdown("**Tekkivad koondarved (eelvaade):**")
            st.dataframe([{"Arve kuupäev": k[0], "Otsing": k[1], "Konto": k[2],
                           "KM": k[3], "Summa": k[4], "Kandeid": k[5]} for k in koondid],
                         use_container_width=True, hide_index=True)
        else:
            st.caption("Lisa reegel, et näha tekkivaid koondarveid.")

        st.markdown(f"**Järelejäänud üksikud kulud:** {len(jaanud)} kannet "
                    f"({sum(x['a'] for x in jaanud):,.2f} €) — vajavad eraldi kodeerimist.")

        if st.button("✅ Kinnita ja loo fail", type="primary", disabled=not koondid):
            wb = Workbook()
            F = "Arial"
            hf = PatternFill("solid", start_color="1F4E78")
            hfc = Font(name=F, bold=True, color="FFFFFF")
            eur = '#,##0.00;[Red](#,##0.00);"-"'
            ws = wb.active
            ws.title = "KOONDARVED"
            for i, h in enumerate(["Arve kuupäev", "Otsing", "Kulukonto", "KM", "Summa", "Kandeid"]):
                c = ws.cell(1, i + 1, h)
                c.font = hfc
                c.fill = hf
            for r0, k in enumerate(koondid, start=2):
                for i, v in enumerate(k):
                    ws.cell(r0, i + 1, v)
                ws.cell(r0, 5).number_format = eur
            ws2 = wb.create_sheet("JARELEJAANUD")
            for i, h in enumerate(["Kuupäev", "Saaja", "Summa"]):
                c = ws2.cell(1, i + 1, h)
                c.font = hfc
                c.fill = hf
            for r0, x in enumerate(sorted(jaanud, key=lambda z: z["d"]), start=2):
                ws2.cell(r0, 1, x["d"])
                ws2.cell(r0, 2, x["n"])
                ws2.cell(r0, 3, round(x["a"], 2)).number_format = eur
            out = os.path.join(tempfile.gettempdir(), "koondarved.xlsx")
            wb.save(out)
            st.success(f"Valmis — {len(koondid)} koondarvet, {len(jaanud)} üksikut alles.")
            st.download_button("⬇️ Laadi alla (Excel)", open(out, "rb").read(),
                               file_name="koondarved.xlsx", mime=XLSX_MIME)

st.divider()
st.caption("Andmeid ei salvestata serverisse — failid töödeldakse ajutiselt ja kustutatakse.")
