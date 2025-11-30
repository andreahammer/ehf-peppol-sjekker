# ehf_peppol_gui_fixed.py
import streamlit as st
import pandas as pd
import requests
import time
import hashlib
import base64
import dns.resolver
from io import BytesIO
import urllib.parse

st.set_page_config(layout="wide")
st.title("Bulk-sjekk: EHF (Peppol BIS Billing)")

# Peppol constants
BILLING_PROFILE = "urn:fdc:peppol.eu:2017:poacc:billing:01:1.0"
IDENTIFIER_SCHEME = "iso6523-actorid-upis"
SML_ZONE = "edelivery.tech.ec.europa.eu"

st.markdown(
    """
    **Instruksjoner:** Last opp en Excel (.xlsx) eller CSV-fil med én kolonne som inneholder organisasjonsnummer (f.eks. 976967631).
    Appen forsøker først Peppol Directory (raskt) og hvis nødvendig gjør den korrekt SMP-lookup via DNS (SHA256 → Base32 → NAPTR).
    """
)

uploaded_file = st.file_uploader("Last opp Excel/CSV med én kolonne organisasjonsnumre", type=["xlsx", "csv"])


# ---------------- helper functions ----------------

def query_peppol_directory(org):
    """
    Query the public Peppol Directory for the given Norwegian orgnumber.
    Returns "Ja" if billing profile is found, "Nei" if not found, "Feil" if request failed.
    """
    try:
        url = "https://directory.peppol.eu/search/1.0/json"

        params = {
            "q": org,
            "country": "NO"
        }

        r = requests.get(url, params=params, timeout=12)

        if r.status_code != 200:
            return "Feil"

        data = r.json()
        matches = data.get("matches", [])

        if not matches:
            return "Nei"

        # Check docTypes for billing support
        for match in matches:
            doctypes = match.get("docTypes", [])
            for doctype in doctypes:
                doc_value = ""
                if isinstance(doctype, dict):
                    doc_value = doctype.get("value", "")
                elif isinstance(doctype, str):
                    doc_value = doctype

                if "billing:3.0" in doc_value.lower():
                    return "Ja"

        return "Nei"

    except Exception:
        return "Feil"


def use_helger_api(org):
    """
    Use Philip Helger's public Peppol API to check participant registration.
    This is more reliable than manual SMP lookups.
    """
    try:
        # URL encode the participant ID
        participant_id = f"iso6523-actorid-upis::0192:{org}"
        encoded_pid = urllib.parse.quote(participant_id, safe='')
        
        # Use the Helger API to query production SML
        url = f"https://peppol.helger.com/api/smpquery/digitprod/{encoded_pid}"
        
        r = requests.get(url, timeout=15)
        
        if r.status_code == 404:
            return "Nei"
        
        if r.status_code != 200:
            return "Feil"
        
        data = r.json()
        
        # Check if participant has any URLs (document types)
        urls = data.get("urls", [])
        
        if not urls:
            return "Nei"
        
        # Check for billing document types
        for entry in urls:
            doc_type = entry.get("documentTypeID", "")
            nice_name = entry.get("niceName", "")
            
            # Check if this is a billing document
            if any(pattern in doc_type.lower() or pattern in nice_name.lower() for pattern in [
                "billing",
                "invoice",
                "creditnote"
            ]):
                return "Ja"
        
        return "Nei"
        
    except Exception as e:
        return "Feil"


def participant_value_for_hash(org):
    """
    The identifier VALUE that gets hashed: for Norway we use "0192:<org>".
    Note: lowercasing and UTF-8 bytes are required by policy.
    """
    return f"0192:{org}"


def hash_base32_no_padding(value):
    """Lowercase utf-8 -> sha256 -> base32 (no padding) -> lowercase as used in examples."""
    v = value.lower().encode("utf-8")
    h = hashlib.sha256(v).digest()
    b32 = base64.b32encode(h).decode("ascii")
    b32_nopad = b32.rstrip("=")
    return b32_nopad.lower()


def lookup_smp_via_dns(org):
    """
    Perform SMP lookup via DNS.
    This is a fallback method if Directory and Helger API don't work.
    """
    try:
        id_value = participant_value_for_hash(org)
        b32 = hash_base32_no_padding(id_value)
        domain = f"{b32}.{IDENTIFIER_SCHEME}.{SML_ZONE}"
        
        # Try NAPTR record
        try:
            answers = dns.resolver.resolve(domain, "NAPTR")
            replacements = []
            for r in answers:
                repl = str(r.replacement).strip(".")
                if repl:
                    replacements.append(repl)
            
            # Found SMP hosts - this means participant is registered
            if replacements:
                return "Ja"
                
        except (dns.resolver.NoAnswer, dns.resolver.NXDOMAIN, dns.resolver.NoNameservers):
            pass
        
        # Try CNAME as fallback
        try:
            answers = dns.resolver.resolve(domain, "CNAME")
            if answers:
                return "Ja"
        except Exception:
            pass
        
        return "Nei"
    except Exception:
        return "Feil"


# -----------------------------------------------------

if uploaded_file:
    # Read file
    try:
        if uploaded_file.name.endswith(".csv"):
            df = pd.read_csv(uploaded_file, dtype=str)
        else:
            df = pd.read_excel(uploaded_file, dtype=str)
    except Exception as e:
        st.error(f"Kunne ikke lese filen: {e}")
        st.stop()

    st.write("Kolonner i filen:", df.columns.tolist())
    col = st.selectbox("Velg kolonnen som inneholder organisasjonsnummer", df.columns.tolist())
    if not col:
        st.stop()

    orgs = (
        df[col]
        .dropna()
        .astype(str)
        .str.strip()
        .str.replace(r'\s+', '', regex=True)
    )
    orgs = orgs[orgs != ""]

    if orgs.empty:
        st.warning("Ingen gyldige organisasjonsnumre funnet.")
        st.stop()

    max_rows = 2000
    if len(orgs) > max_rows:
        st.warning(f"Filen inneholder {len(orgs)} rader. Del gjerne opp til under {max_rows} rader.")
        st.stop()

    results = []
    progress = st.progress(0)
    status = st.empty()

    total = len(orgs)
    for idx, org in enumerate(orgs, start=1):
        status.text(f"Sjekker ({idx}/{total}): {org}")

        # 1) Brreg
        brreg_name = "Feil"
        try:
            r = requests.get(f"https://data.brreg.no/enhetsregisteret/api/enheter/{org}", timeout=10)
            if r.status_code == 200:
                brreg_name = r.json().get("navn", "Ukjent")
            elif r.status_code == 404:
                brreg_name = "Ikke funnet"
            else:
                brreg_name = "Feil"
        except:
            brreg_name = "Feil"

        # 2) Peppol Directory (first attempt)
        peppol_dir = query_peppol_directory(org)
        
        # 3) If Directory failed or said no, try Helger API (more reliable)
        peppol_final = peppol_dir
        if peppol_dir in ("Nei", "Feil"):
            time.sleep(0.3)
            helger_res = use_helger_api(org)
            
            # Helger API is authoritative - use its result
            if helger_res == "Ja":
                peppol_final = "Ja"
            elif helger_res == "Nei":
                peppol_final = "Nei"
            else:
                # Both failed - try DNS as last resort
                time.sleep(0.3)
                dns_res = lookup_smp_via_dns(org)
                peppol_final = dns_res

        results.append({
            "Organisasjonsnummer": org,
            "Firmanavn": brreg_name,
            "EHF (Peppol BIS Billing)": peppol_final,
            "Metode": "Directory" if peppol_dir == "Ja" else ("Helger API" if peppol_final == "Ja" else "DNS/Ukjent")
        })

        # Rate limiting
        time.sleep(0.5)
        progress.progress(idx / total)

    res_df = pd.DataFrame(results)
    st.dataframe(res_df, use_container_width=True)

    # Download excel
    def to_excel_bytes(df_out):
        out = BytesIO()
        with pd.ExcelWriter(out, engine="openpyxl") as writer:
            df_out.to_excel(writer, index=False, sheet_name="result")
        return out.getvalue()

    excel_bytes = to_excel_bytes(res_df)
    st.download_button("Last ned resultat (Excel)", data=excel_bytes,
                       file_name="ehf_check_results_fixed.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

else:
    st.info("Last opp en fil for å starte sjekken.")