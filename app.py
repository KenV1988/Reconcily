"""
Veebiliides (Streamlit) — Raamatupidamise võrdlustööriist
=========================================================
Kasutab sama loogikat mis pangavordlus_universaalne.py.
Käivitamine kohalikult:
    pip install streamlit openpyxl xlrd
    streamlit run app.py
Avaneb brauseris (http://localhost:8501).

NB! Tööriist on mõeldud kasutamiseks AINULT oma arvutis (localhost).
Üleslaaditud failid kirjutatakse ajutisse kausta ja kustutatakse kohe pärast
lugemist; aruanne koostatakse mälus ja kettale seda ei salvestata.
"""
import contextlib
import io
import os
import shutil
import tempfile
import streamlit as st
import pangavordlus_universaalne as P

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

st.set_page_config(page_title="Raamatupidamise tööriist", page_icon="📊", layout="centered")
st.title("📊 Raamatupidamise võrdlustööriist")
st.caption("Panga ja pearaamatu võrdlus · Bilanss ja kasumiaruanne · Käibemaks (programm vs EMTA)")


@contextlib.contextmanager
def ajutised_failid(*uploaded):
    """Kirjutab üleslaaditud failid selle käivituse OMA ajutisse kausta (laiend säilib)
    ja kustutab kogu kausta alati, ka vea korral."""
    kaust = tempfile.mkdtemp(prefix="reconcily_")
    try:
        teed = []
        for i, u in enumerate(uploaded):
            suffix = os.path.splitext(u.name)[1] or ".csv"
            tee = os.path.join(kaust, f"sisend_{i}{suffix}")
            with open(tee, "wb") as f:
                f.write(u.getbuffer())
            teed.append(tee)
        yield teed
    finally:
        shutil.rmtree(kaust, ignore_errors=True)


def naita_viga(e):
    """Ootuspärane viga (vale fail vms) -> selge sõnum; muu -> ootamatu viga."""
    if isinstance(e, P.ReconcilyError):
        st.error(f"Viga: {e}")
    else:
        st.error(f"Ootamatu viga ({type(e).__name__}): {e}")


def kmd_ettevote(nimi):
    if (nimi.lower() in ('ledger', 'programm', 'emta', 'toimingud', 'aruanne', '')
            or nimi.strip().isdigit() or len(nimi.strip()) < 3):
        return 'Ettevõtte nimi'
    return nimi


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
        try:
            with st.spinner("Töötlen..."), ajutised_failid(pank_f, prog_f) as (pank_p, prog_p):
                ettevote = ettevote_sisend.strip() or P.tuvasta_ettevote_sisust(prog_p) \
                    or P.tuvasta_ettevote(pank_f.name, prog_f.name)
                aasta = aasta_sisend.strip() or P.tuvasta_aasta(pank_f.name, prog_f.name)

                vahele = []
                bank = P.loe_pank(pank_p, vahele)
                prog, alg, lopp = P.loe_programm(prog_p, konto.strip(), vahele)
                P.sobita(bank, prog)
                P.leia_ristviited(bank, prog)
                puhver = io.BytesIO()
                P.koosta_excel(bank, prog, alg, lopp, puhver, ettevote, aasta, vahele)

                miss = sum(1 for b in bank if not b['matched'] and not b['xref'])
                only = sum(1 for p in prog if not p['matched'] and not p['xref'])
                xr = sum(1 for b in bank if not b['matched'] and b['xref'])

            st.success(f"Valmis — {ettevote} {aasta}")
            m1, m2, m3 = st.columns(3)
            m1.metric("Programmist puudu", miss)
            m2.metric("Ainult programmis", only)
            m3.metric("Sendivahe-vasted", xr)
            if vahele:
                st.warning(f"{len(vahele)} rida jäi lugemata ja EI osale võrdluses "
                           f"(vt aruande leht ⑤ VAHELE_JAETUD).")
            st.download_button("⬇️ Laadi alla Exceli aruanne", puhver.getvalue(),
                               file_name=f"{P.slug(ettevote)}_vastavus_{aasta}.xlsx", mime=XLSX_MIME)
        except Exception as e:
            naita_viga(e)

# ---------------------------------------------------------------------------
elif funktsioon == "Bilanss ja kasumiaruanne":
    st.subheader("Bilanss ja kasumiaruanne")
    prog_f = st.file_uploader("Pearaamat kõigi kontodega (CSV / XLSX / XLS)",
                              type=["csv", "xlsx", "xls"], key="led")

    if st.button("Koosta aruanded", type="primary", disabled=not prog_f):
        try:
            with st.spinner("Töötlen..."), ajutised_failid(prog_f) as (prog_p,):
                ettevote = ettevote_sisend.strip() or P.tuvasta_ettevote_sisust(prog_p) \
                    or P.tuvasta_ettevote(prog_f.name)
                aasta = aasta_sisend.strip() or P.tuvasta_aasta(prog_f.name)
                puhver = io.BytesIO()
                t, k, kasum, v, koh, ok, pb_vahe = P.koosta_aruanded(prog_p, puhver, ettevote, aasta)

            st.success(f"Valmis — {ettevote} {aasta}")
            m1, m2, m3 = st.columns(3)
            m1.metric("Äritulud", f"{t:,.2f}")
            m2.metric("Ärikulud", f"{k:,.2f}")
            m3.metric("Aruandeaasta kasum", f"{kasum:,.2f}")
            m1.metric("Varad", f"{v:,.2f}")
            m2.metric("Kohustused", f"{koh:,.2f}")
            m3.metric("Omakapital (tuletatud)", f"{ok:,.2f}")
            if pb_vahe:
                st.warning(f"Kontroll ei klapi: deebet − kreedit = {pb_vahe:+,.2f} € (peaks olema 0). "
                           f"Pearaamat pole täielik või osa ridu jäi lugemata.")
            st.download_button("⬇️ Laadi alla aruanded (Excel)", puhver.getvalue(),
                               file_name=f"{P.slug(ettevote)}_aruanded_{aasta}.xlsx", mime=XLSX_MIME)
        except Exception as e:
            naita_viga(e)

# ---------------------------------------------------------------------------
elif funktsioon == "Käibemaks (programm vs EMTA)":
    st.subheader("Käibemaks — programm vs EMTA")
    st.caption("Leiab parandused (tehtud aasta järgi) ja ebakõlad EMTA deklaratsioonidega.")
    led_f = st.file_uploader("1) Käibemaksu pearaamat — konto 21510 vms (CSV / XLSX)",
                             type=["csv", "xlsx", "xls"], key="kmled")
    emta_f = st.file_uploader("2) EMTA toimingute fail (CSV)",
                              type=["csv", "xlsx", "xls"], key="kmemta")

    if st.button("Võrdle käibemaksu", type="primary", disabled=not (led_f and emta_f)):
        try:
            with st.spinner("Töötlen..."), ajutised_failid(led_f, emta_f) as (led_p, emta_p):
                ettevote = kmd_ettevote(ettevote_sisend.strip() or P.tuvasta_ettevote_sisust(led_p)
                                        or P.tuvasta_ettevote(led_f.name))
                aasta = aasta_sisend.strip() or P.tuvasta_aasta(led_f.name, emta_f.name)
                puhver = io.BytesIO()
                n_par, ebak = P.koosta_kaibemaks(led_p, emta_p, puhver, ettevote)

            st.success(f"Valmis — {ettevote}")
            m1, m2 = st.columns(2)
            m1.metric("Parandusi kokku", n_par)
            m2.metric("Lahendamata ebakõlasid", len(ebak))
            if ebak:
                st.write("**Lahendamata ebakõlad (üle 1 €):**")
                st.table({"Periood": [p for p, _ in ebak],
                          "Vahe (€)": [f"{d:+.2f}" for _, d in ebak]})
            st.download_button("⬇️ Laadi alla käibemaksu võrdlus (Excel)", puhver.getvalue(),
                               file_name=f"{P.slug(ettevote)}_kaibemaks_{aasta}.xlsx", mime=XLSX_MIME)
        except Exception as e:
            naita_viga(e)

# ---------------------------------------------------------------------------
else:  # Kulude koondamine (SmartAccounts ettevalmistus)
    from collections import Counter

    st.subheader("Kulude koondamine — koondarvete reeglid")
    st.caption("Lisa otsingusõnu (nt alexela, circle k, maksekeskus). Vali konto + KM. "
               "Näed kohe, mis läheb kuukoondarveteks ja mis jääb üksikuks — enne kui kinnitad.")

    c1, c2 = st.columns(2)
    pank_f = c1.file_uploader("Pangaväljavõte (CSV/XLSX)", type=["csv", "xlsx", "xls"], key="kk_pank")
    prog_f = c2.file_uploader("Pearaamat (CSV/XLSX)", type=["csv", "xlsx", "xls"], key="kk_prog")

    if pank_f and prog_f:
        sig = (pank_f.name, getattr(pank_f, "size", 0), prog_f.name, getattr(prog_f, "size", 0))
        if st.session_state.get("kk_sig") != sig:
            try:
                with st.spinner("Sobitan panga ja pearaamatu..."), \
                        ajutised_failid(pank_f, prog_f) as (pp, gp):
                    vahele = []
                    bank = P.loe_pank(pp, vahele)
                    prog, _, _ = P.loe_programm(gp, vahele=vahele)
                    P.sobita(bank, prog)
                    st.session_state.kk_B = [{"d": str(b["date"]), "n": b["name"], "a": b["amt"]}
                                             for b in bank if not b["matched"] and b["dir"] == "OUT"]
                    st.session_state.kk_vahele = len(vahele)
                    st.session_state.kk_sig = sig
                    st.session_state.kk_rules = []
            except Exception as e:
                naita_viga(e)
                st.stop()

        B = st.session_state.get("kk_B", [])
        st.info(f"Sobitamata kulusid (Grupp B): {len(B)} kannet, "
                f"{sum(x['a'] for x in B):,.2f} €")

        if st.session_state.get("kk_vahele"):
            st.warning(f"{st.session_state.kk_vahele} rida jäi failidest lugemata — "
                       f"täpse nimekirja saad funktsioonist 'Panga ja pearaamatu võrdlus'.")

        # arvuta koondid + ülejäänud (session_state reeglite põhjal)
        koondid, jaanud = P.arvuta_koondid(B, st.session_state.get("kk_rules", []))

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
            puhver = io.BytesIO()
            P.koosta_koondarved(koondid, jaanud, puhver)
            st.success(f"Valmis — {len(koondid)} koondarvet, {len(jaanud)} üksikut alles.")
            st.download_button("⬇️ Laadi alla (Excel)", puhver.getvalue(),
                               file_name="koondarved.xlsx", mime=XLSX_MIME)

st.divider()
st.caption("Töötab ainult sinu arvutis. Üleslaaditud failid kustutatakse kohe pärast lugemist; "
           "aruannet kettale ei salvestata.")
