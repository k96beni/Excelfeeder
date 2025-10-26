"""
ChargeNode Migration Manager - Streamlit App
A modern web interface for managing Account and Functional ID data
"""

import streamlit as st
import pandas as pd
import numpy as np
from pathlib import Path
from datetime import datetime
import openpyxl
from openpyxl import load_workbook

# Page config
st.set_page_config(
    page_title="ChargeNode Migration Manager",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom CSS
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        font-weight: bold;
        color: #1E88E5;
        margin-bottom: 1rem;
    }
    .stat-card {
        background-color: #f0f2f6;
        padding: 1rem;
        border-radius: 0.5rem;
        text-align: center;
    }
    .stat-number {
        font-size: 2rem;
        font-weight: bold;
        margin-bottom: 0.5rem;
    }
    .stat-label {
        font-size: 0.9rem;
        color: #666;
    }
    .critical {
        color: #D32F2F;
        font-weight: bold;
    }
    .warning {
        color: #FF9800;
        font-weight: bold;
    }
    .success {
        color: #4CAF50;
        font-weight: bold;
    }
    .filter-btn {
        margin: 0.2rem;
    }
</style>
""", unsafe_allow_html=True)

# Constants - Column positions
COLS = {
    'FUNC_LOC_ID': 'D_Location (2).Functional Location Id',
    'ACCOUNT_ID': 'Account ID clean',
    'COMPANY_NAME': 'Företagsnamn',
    'PROPERTY_NAME': 'Fastighetsnamn',
    'ADDRESS': 'Address',
    'CITY': 'Stad',
    'METHOD': 'Metod',
    'NUM_W': '# W',
    'NUM_UTTAG': '# Uttag ',
    'NUM_FIDS': '# F IDs',
    'LATITUDE': 'Latitud',
    'LONGITUDE': 'Longitud',
    'HARDWARE': 'Hårdvara',
    'TID_DEK': 'Tid dek',
    'CAR': 'Bil',
    'WEEK': 'Vecka',
    'INDICATIVE_DATE': 'Indikativt datum',
    'CONTACT_NAME': 'Namn',
    'EMAIL': 'Email adress',
    'PHONE': 'Telefon',
    'AVAILABILITY': 'Tillgänglighet',
    'ACCESS_INFO': 'Access info',
    'STATUS': 'Status',
    'GOOGLE_MAPS': 'Länk till fysisk plats',
    'WEBSITE': 'Website',
    'NOTES': 'Anteckningar kring samtal med kund',
    'MAIN_CONTACT': 'Main Contact'  # New column!
}

# Session state initialization
if 'df' not in st.session_state:
    st.session_state.df = None
if 'excel_path' not in st.session_state:
    st.session_state.excel_path = None
if 'last_saved' not in st.session_state:
    st.session_state.last_saved = None

# Helper functions
def is_location_closed(availability):
    """Check if location is closed"""
    if pd.isna(availability):
        return False
    av_lower = str(availability).lower()
    keywords = ['stängd', 'låst', 'grindar stängda', 'stängt', 'locked', 'closed', 'port stängd']
    return any(keyword in av_lower for keyword in keywords)

def is_critical(row):
    """Check if location is critical (closed without access info)"""
    closed = is_location_closed(row[COLS['AVAILABILITY']])
    no_access = pd.isna(row[COLS['ACCESS_INFO']]) or str(row[COLS['ACCESS_INFO']]).strip() == ''
    return closed and no_access

def get_status_emoji(row):
    """Get status emoji based on criticality"""
    if is_critical(row):
        return "🔴"
    elif is_location_closed(row[COLS['AVAILABILITY']]):
        return "🟡"
    else:
        return "🟢"

def load_excel_file(file_path):
    """Load Excel file with proper data types"""
    try:
        df = pd.read_excel(file_path, sheet_name='Functional ID_Site info', engine='openpyxl')
        
        # Convert numeric columns
        numeric_cols = [COLS['NUM_W'], COLS['NUM_UTTAG'], COLS['NUM_FIDS'], COLS['TID_DEK']]
        for col in numeric_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0).astype(int)
        
        # Add status emoji column
        df['Status_Emoji'] = df.apply(get_status_emoji, axis=1)
        
        # Add is_critical column for filtering
        df['Is_Critical'] = df.apply(is_critical, axis=1)
        
        # Add is_closed column
        df['Is_Closed'] = df[COLS['AVAILABILITY']].apply(is_location_closed)
        
        return df
    except Exception as e:
        st.error(f"Fel vid laddning av Excel-fil: {e}")
        return None

def save_to_excel(df, file_path):
    """Save dataframe back to Excel, preserving VBA and formatting"""
    try:
        # Load workbook with VBA
        wb = load_workbook(file_path, keep_vba=True)
        ws = wb['Functional ID_Site info']
        
        # Get column mapping
        header_row = [cell.value for cell in ws[1]]
        
        # Update only editable columns
        editable_cols = [
            COLS['CONTACT_NAME'],
            COLS['EMAIL'],
            COLS['PHONE'],
            COLS['AVAILABILITY'],
            COLS['ACCESS_INFO'],
            COLS['STATUS'],
            COLS['NOTES'],
            COLS['MAIN_CONTACT']
        ]
        
        for col_name in editable_cols:
            if col_name in df.columns and col_name in header_row:
                col_idx = header_row.index(col_name) + 1  # Excel is 1-indexed
                
                # Update each row (skip header)
                for row_idx, value in enumerate(df[col_name], start=2):
                    ws.cell(row=row_idx, column=col_idx).value = value
        
        # Save
        wb.save(file_path)
        st.session_state.last_saved = datetime.now()
        return True
        
    except Exception as e:
        st.error(f"Fel vid sparning: {e}")
        return False

def aggregate_by_account(df):
    """Aggregate data by Account"""
    agg_dict = {
        COLS['COMPANY_NAME']: 'first',
        COLS['FUNC_LOC_ID']: 'count',  # Count of Functional IDs
        COLS['NUM_UTTAG']: 'sum',
        COLS['METHOD']: 'first',
        COLS['WEEK']: 'first',
        COLS['CONTACT_NAME']: lambda x: x.mode()[0] if len(x.mode()) > 0 else '',
        COLS['PHONE']: lambda x: x.mode()[0] if len(x.mode()) > 0 else '',
        'Is_Critical': 'sum',
        'Is_Closed': 'sum'
    }
    
    accounts = df.groupby(COLS['ACCOUNT_ID']).agg(agg_dict).reset_index()
    accounts.columns = ['Account_ID', 'Company_Name', 'Total_FIDs', 'Total_Uttag', 
                       'Method', 'Week', 'Contact_Name', 'Phone', 
                       'Critical_Count', 'Closed_Count']
    
    # Add status
    def get_account_status(row):
        if row['Critical_Count'] > 0:
            return "🔴"
        elif row['Closed_Count'] > 0:
            return "🟡"
        else:
            return "🟢"
    
    accounts['Status'] = accounts.apply(get_account_status, axis=1)
    
    return accounts

# Main App
def main():
    st.markdown('<div class="main-header">⚡ ChargeNode Migration Manager</div>', unsafe_allow_html=True)
    
    # Sidebar - File Selection
    with st.sidebar:
        st.header("📁 Filhantering")
        
        # Option 1: Enter OneDrive path
        st.subheader("OneDrive Sync (Rekommenderas)")
        default_path = r"C:\Users\Niklas\OneDrive - ChargeNode\Master_FINAL_with_MainContact.xlsm"
        excel_path = st.text_input(
            "Sökväg till OneDrive-synkad fil:",
            value=default_path,
            help="Ändra till din faktiska OneDrive-sökväg"
        )
        
        if st.button("📂 Ladda fil från OneDrive", type="primary"):
            if Path(excel_path).exists():
                st.session_state.excel_path = excel_path
                st.session_state.df = load_excel_file(excel_path)
                if st.session_state.df is not None:
                    st.success(f"✓ Fil laddad! {len(st.session_state.df)} rader")
            else:
                st.error("Filen finns inte! Kontrollera sökvägen.")
        
        st.divider()
        
        # Option 2: File upload (backup)
        st.subheader("Eller Ladda upp fil")
        uploaded_file = st.file_uploader(
            "Välj Excel-fil från SharePoint",
            type=['xlsx', 'xlsm'],
            help="Ladda ner från SharePoint först"
        )
        
        if uploaded_file is not None:
            # Save temporarily
            temp_path = f"/tmp/{uploaded_file.name}"
            with open(temp_path, "wb") as f:
                f.write(uploaded_file.getbuffer())
            st.session_state.excel_path = temp_path
            st.session_state.df = load_excel_file(temp_path)
            if st.session_state.df is not None:
                st.success(f"✓ Fil uppladdad! {len(st.session_state.df)} rader")
        
        st.divider()
        
        # Save button
        if st.session_state.df is not None and st.session_state.excel_path is not None:
            if st.button("💾 Spara ändringar till Excel", type="primary"):
                if save_to_excel(st.session_state.df, st.session_state.excel_path):
                    st.success("✓ Ändringar sparade!")
                    if st.session_state.last_saved:
                        st.caption(f"Senast sparad: {st.session_state.last_saved.strftime('%H:%M:%S')}")
            
            # Download button (for uploaded files)
            if "/tmp/" in st.session_state.excel_path:
                with open(st.session_state.excel_path, "rb") as f:
                    st.download_button(
                        "📥 Ladda ner uppdaterad fil",
                        data=f,
                        file_name="Master_UPDATED.xlsm",
                        mime="application/vnd.ms-excel.sheet.macroEnabled.12"
                    )
        
        st.divider()
        st.caption("💡 Tips: Använd OneDrive sync för automatisk backup till SharePoint!")
    
    # Check if data is loaded
    if st.session_state.df is None:
        st.info("👈 Ladda Excel-fil från sidomenyn för att komma igång!")
        st.markdown("### 📖 Instruktioner")
        st.markdown("""
        **OneDrive Sync (Rekommenderas):**
        1. Öppna SharePoint i webbläsare
        2. Högerklicka på mappen → "Sync"
        3. OneDrive synkar filen till din dator
        4. Ange sökväg i sidomenyn (t.ex. `C:\\Users\\Niklas\\OneDrive - ChargeNode\\...`)
        5. Klicka "Ladda fil från OneDrive"
        6. Arbeta i appen
        7. Klicka "Spara ändringar" - OneDrive synkar automatiskt tillbaka!
        
        **Eller ladda upp manuellt:**
        1. Ladda ner Excel-fil från SharePoint
        2. Välj fil i "Ladda upp fil"-sektionen
        3. Arbeta i appen
        4. Ladda ner uppdaterad fil
        5. Ladda upp till SharePoint manuellt
        """)
        return
    
    df = st.session_state.df
    
    # Dashboard
    st.header("📊 Dashboard")
    
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        st.markdown(f"""
        <div class="stat-card">
            <div class="stat-number">{df[COLS['ACCOUNT_ID']].nunique()}</div>
            <div class="stat-label">Accounts</div>
        </div>
        """, unsafe_allow_html=True)
    
    with col2:
        st.markdown(f"""
        <div class="stat-card">
            <div class="stat-number">{len(df)}</div>
            <div class="stat-label">Functional IDs</div>
        </div>
        """, unsafe_allow_html=True)
    
    with col3:
        total_uttag = df[COLS['NUM_UTTAG']].sum()
        st.markdown(f"""
        <div class="stat-card">
            <div class="stat-number">{total_uttag:,}</div>
            <div class="stat-label">Uttag</div>
        </div>
        """, unsafe_allow_html=True)
    
    with col4:
        critical_count = df['Is_Critical'].sum()
        st.markdown(f"""
        <div class="stat-card">
            <div class="stat-number critical">🔴 {critical_count}</div>
            <div class="stat-label">KRITISKT<br>Stängda utan Access info</div>
        </div>
        """, unsafe_allow_html=True)
    
    # Progress bar
    closed_count = df['Is_Closed'].sum()
    if closed_count > 0:
        completion = ((closed_count - critical_count) / closed_count) * 100
        st.progress(completion / 100, text=f"Kompletteringsgrad: {completion:.1f}% ({closed_count - critical_count}/{closed_count} stängda platser färdigbehandlade)")
    
    st.divider()
    
    # Filters
    st.header("🔍 Filter & Sökning")
    
    # Quick filter buttons
    col1, col2, col3, col4, col5, col6 = st.columns(6)
    
    with col1:
        if st.button("🔴 Stängda UTAN Access", use_container_width=True):
            st.session_state.filter_mode = 'critical'
    with col2:
        if st.button("🟡 Alla stängda", use_container_width=True):
            st.session_state.filter_mode = 'closed'
    with col3:
        if st.button("🟢 Öppna platser", use_container_width=True):
            st.session_state.filter_mode = 'open'
    with col4:
        if st.button("⚪ Alla platser", use_container_width=True):
            st.session_state.filter_mode = 'all'
    with col5:
        if st.button("👤 Saknar kontakt", use_container_width=True):
            st.session_state.filter_mode = 'no_contact'
    with col6:
        if st.button("📧 Saknar email", use_container_width=True):
            st.session_state.filter_mode = 'no_email'
    
    # Advanced filters
    col1, col2, col3 = st.columns(3)
    
    with col1:
        search_text = st.text_input("🔍 Fri textsökning", placeholder="Sök företag, address, stad...")
    
    with col2:
        cities = ['Alla'] + sorted(df[COLS['CITY']].dropna().unique().tolist())
        selected_city = st.selectbox("📍 Stad", cities)
    
    with col3:
        weeks = ['Alla'] + sorted(df[COLS['WEEK']].dropna().unique().tolist())
        selected_week = st.selectbox("📅 Vecka", weeks)
    
    # Apply filters
    filtered_df = df.copy()
    
    # Quick filter
    if hasattr(st.session_state, 'filter_mode'):
        if st.session_state.filter_mode == 'critical':
            filtered_df = filtered_df[filtered_df['Is_Critical']]
        elif st.session_state.filter_mode == 'closed':
            filtered_df = filtered_df[filtered_df['Is_Closed']]
        elif st.session_state.filter_mode == 'open':
            filtered_df = filtered_df[~filtered_df['Is_Closed']]
        elif st.session_state.filter_mode == 'no_contact':
            filtered_df = filtered_df[filtered_df[COLS['CONTACT_NAME']].isna() | (filtered_df[COLS['CONTACT_NAME']] == '')]
        elif st.session_state.filter_mode == 'no_email':
            filtered_df = filtered_df[filtered_df[COLS['EMAIL']].isna() | (filtered_df[COLS['EMAIL']] == '')]
    
    # Text search
    if search_text:
        mask = (
            filtered_df[COLS['COMPANY_NAME']].astype(str).str.contains(search_text, case=False, na=False) |
            filtered_df[COLS['PROPERTY_NAME']].astype(str).str.contains(search_text, case=False, na=False) |
            filtered_df[COLS['ADDRESS']].astype(str).str.contains(search_text, case=False, na=False) |
            filtered_df[COLS['CITY']].astype(str).str.contains(search_text, case=False, na=False) |
            filtered_df[COLS['CONTACT_NAME']].astype(str).str.contains(search_text, case=False, na=False)
        )
        filtered_df = filtered_df[mask]
    
    # City filter
    if selected_city != 'Alla':
        filtered_df = filtered_df[filtered_df[COLS['CITY']] == selected_city]
    
    # Week filter
    if selected_week != 'Alla':
        filtered_df = filtered_df[filtered_df[COLS['WEEK']] == selected_week]
    
    st.info(f"Visar {len(filtered_df)} av {len(df)} platser")
    
    st.divider()
    
    # Main content - Tabs
    tab1, tab2, tab3 = st.tabs(["📋 Accounts", "📍 Functional IDs", "✏️ Redigera"])
    
    with tab1:
        st.subheader("Account-översikt")
        
        # Aggregate accounts
        accounts = aggregate_by_account(filtered_df)
        
        # Sort by critical first
        accounts = accounts.sort_values('Critical_Count', ascending=False)
        
        # Display accounts
        for _, acc in accounts.iterrows():
            with st.expander(
                f"{acc['Status']} {acc['Company_Name']} | {acc['Total_FIDs']} FIDs | {acc['Total_Uttag']} Uttag | Vecka {acc['Week']}",
                expanded=acc['Critical_Count'] > 0  # Auto-expand critical
            ):
                col1, col2 = st.columns([2, 1])
                
                with col1:
                    st.write(f"**Account ID:** {acc['Account_ID']}")
                    st.write(f"**Metod:** {acc['Method']}")
                    st.write(f"**Vanligaste kontakt:** {acc['Contact_Name']}")
                    st.write(f"**Vanligaste telefon:** {acc['Phone']}")
                    
                    if acc['Critical_Count'] > 0:
                        st.error(f"⚠️ {acc['Critical_Count']} stängda platser utan Access info!")
                
                with col2:
                    st.metric("Functional IDs", acc['Total_FIDs'])
                    st.metric("Uttag", acc['Total_Uttag'])
                    st.metric("Stängda", acc['Closed_Count'])
                
                # Show Functional IDs for this account
                account_fids = filtered_df[filtered_df[COLS['ACCOUNT_ID']] == acc['Account_ID']]
                
                st.markdown("**Functional IDs:**")
                for _, fid in account_fids.iterrows():
                    cols = st.columns([0.5, 2, 1.5, 1, 1])
                    cols[0].write(fid['Status_Emoji'])
                    cols[1].write(fid[COLS['PROPERTY_NAME']])
                    cols[2].write(fid[COLS['CITY']])
                    cols[3].write(fid[COLS['CONTACT_NAME']] if pd.notna(fid[COLS['CONTACT_NAME']]) else "-")
                    
                    # Main Contact checkbox
                    is_main = fid[COLS['MAIN_CONTACT']] == 'YES' if pd.notna(fid[COLS['MAIN_CONTACT']]) else False
                    if cols[4].checkbox("Main", value=is_main, key=f"main_{fid[COLS['FUNC_LOC_ID']]}"):
                        # Update dataframe
                        idx = df[df[COLS['FUNC_LOC_ID']] == fid[COLS['FUNC_LOC_ID']]].index[0]
                        df.at[idx, COLS['MAIN_CONTACT']] = 'YES'
                        st.session_state.df = df
                    else:
                        idx = df[df[COLS['FUNC_LOC_ID']] == fid[COLS['FUNC_LOC_ID']]].index[0]
                        df.at[idx, COLS['MAIN_CONTACT']] = ''
                        st.session_state.df = df
    
    with tab2:
        st.subheader("Functional IDs - Detaljvy")
        
        # Display columns selection
        display_cols = [
            'Status_Emoji',
            COLS['FUNC_LOC_ID'],
            COLS['COMPANY_NAME'],
            COLS['PROPERTY_NAME'],
            COLS['CITY'],
            COLS['CONTACT_NAME'],
            COLS['EMAIL'],
            COLS['PHONE'],
            COLS['AVAILABILITY'],
            COLS['NUM_UTTAG'],
            COLS['WEEK'],
            COLS['MAIN_CONTACT']
        ]
        
        display_df = filtered_df[display_cols].copy()
        display_df = display_df.rename(columns={'Status_Emoji': 'Status'})
        
        # Highlight critical rows
        def highlight_critical(row):
            if row['Status'] == '🔴':
                return ['background-color: #ffebee'] * len(row)
            elif row['Status'] == '🟡':
                return ['background-color: #fff3e0'] * len(row)
            else:
                return [''] * len(row)
        
        styled_df = display_df.style.apply(highlight_critical, axis=1)
        
        st.dataframe(styled_df, use_container_width=True, height=600)
    
    with tab3:
        st.subheader("✏️ Redigera Functional ID")
        
        # Select Functional ID to edit
        func_ids = filtered_df[COLS['FUNC_LOC_ID']].tolist()
        selected_fid = st.selectbox(
            "Välj Functional ID att redigera:",
            func_ids,
            format_func=lambda x: f"{x} - {filtered_df[filtered_df[COLS['FUNC_LOC_ID']] == x][COLS['COMPANY_NAME']].values[0]}"
        )
        
        if selected_fid:
            # Get row
            fid_data = df[df[COLS['FUNC_LOC_ID']] == selected_fid].iloc[0]
            fid_idx = df[df[COLS['FUNC_LOC_ID']] == selected_fid].index[0]
            
            # Non-editable info
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown("**📍 Platsinfo (icke-editerbart)**")
                st.text(f"Företag: {fid_data[COLS['COMPANY_NAME']]}")
                st.text(f"Fastighet: {fid_data[COLS['PROPERTY_NAME']]}")
                st.text(f"Address: {fid_data[COLS['ADDRESS']]}")
                st.text(f"Stad: {fid_data[COLS['CITY']]}")
                st.text(f"Metod: {fid_data[COLS['METHOD']]}")
            
            with col2:
                st.markdown("**⚡ Teknisk data (icke-editerbart)**")
                st.text(f"Uttag: {fid_data[COLS['NUM_UTTAG']]}")
                st.text(f"Hårdvara: {fid_data[COLS['HARDWARE']]}")
                st.text(f"Bil: {fid_data[COLS['CAR']]}")
                st.text(f"Vecka: {fid_data[COLS['WEEK']]}")
            
            st.divider()
            
            # Editable fields
            st.markdown("**✏️ Editerbara fält**")
            
            col1, col2 = st.columns(2)
            
            with col1:
                new_contact = st.text_input(
                    "👤 Kontaktperson",
                    value=fid_data[COLS['CONTACT_NAME']] if pd.notna(fid_data[COLS['CONTACT_NAME']]) else "",
                    key=f"contact_{selected_fid}"
                )
                
                new_email = st.text_input(
                    "📧 Email",
                    value=fid_data[COLS['EMAIL']] if pd.notna(fid_data[COLS['EMAIL']]) else "",
                    key=f"email_{selected_fid}"
                )
                
                new_phone = st.text_input(
                    "📞 Telefon",
                    value=fid_data[COLS['PHONE']] if pd.notna(fid_data[COLS['PHONE']]) else "",
                    key=f"phone_{selected_fid}"
                )
            
            with col2:
                availability_options = [
                    "Öppet utomhus",
                    "Grindar stängda",
                    "Garage öppet",
                    "Låst",
                    "Port stängd",
                    "Annan"
                ]
                
                current_availability = fid_data[COLS['AVAILABILITY']] if pd.notna(fid_data[COLS['AVAILABILITY']]) else "Öppet utomhus"
                if current_availability not in availability_options:
                    availability_options.append(current_availability)
                
                new_availability = st.selectbox(
                    "🚪 Tillgänglighet",
                    availability_options,
                    index=availability_options.index(current_availability) if current_availability in availability_options else 0,
                    key=f"avail_{selected_fid}"
                )
                
                # Main Contact checkbox
                is_main = fid_data[COLS['MAIN_CONTACT']] == 'YES' if pd.notna(fid_data[COLS['MAIN_CONTACT']]) else False
                new_main_contact = st.checkbox(
                    "⭐ Main Contact för detta Account",
                    value=is_main,
                    key=f"main_edit_{selected_fid}"
                )
            
            # Access info (critical if closed)
            is_closed_loc = is_location_closed(new_availability)
            
            if is_closed_loc:
                st.warning("⚠️ Denna plats är stängd/låst - Access info är KRITISKT!")
            
            new_access_info = st.text_area(
                "🔑 Access info",
                value=fid_data[COLS['ACCESS_INFO']] if pd.notna(fid_data[COLS['ACCESS_INFO']]) else "",
                height=100,
                help="Beskriv hur tekniker får tillträde (portkod, nyckel, kontakta vaktmästare, etc.)",
                key=f"access_{selected_fid}"
            )
            
            # Notes
            new_notes = st.text_area(
                "📝 Anteckningar",
                value=fid_data[COLS['NOTES']] if pd.notna(fid_data[COLS['NOTES']]) else "",
                height=100,
                key=f"notes_{selected_fid}"
            )
            
            # Links
            col1, col2 = st.columns(2)
            with col1:
                if pd.notna(fid_data[COLS['GOOGLE_MAPS']]):
                    st.link_button("🌍 Öppna Google Maps", fid_data[COLS['GOOGLE_MAPS']])
            with col2:
                if pd.notna(fid_data[COLS['WEBSITE']]):
                    st.link_button("🔗 Öppna Website", fid_data[COLS['WEBSITE']])
            
            # Save button
            if st.button("💾 Spara ändringar", type="primary", use_container_width=True):
                # Validate
                if is_closed_loc and (not new_access_info or new_access_info.strip() == ''):
                    if not st.checkbox("⚠️ Platsen är stängd utan Access info. Spara ändå?", key=f"confirm_{selected_fid}"):
                        st.error("Spara avbruten. Fyll i Access info för stängda platser!")
                        st.stop()
                
                # Update dataframe
                df.at[fid_idx, COLS['CONTACT_NAME']] = new_contact
                df.at[fid_idx, COLS['EMAIL']] = new_email
                df.at[fid_idx, COLS['PHONE']] = new_phone
                df.at[fid_idx, COLS['AVAILABILITY']] = new_availability
                df.at[fid_idx, COLS['ACCESS_INFO']] = new_access_info
                df.at[fid_idx, COLS['NOTES']] = new_notes
                df.at[fid_idx, COLS['MAIN_CONTACT']] = 'YES' if new_main_contact else ''
                
                # Update session state
                st.session_state.df = df
                
                st.success("✓ Ändringar sparade i minnet! Klicka 'Spara ändringar till Excel' i sidomenyn för att spara till fil.")
                
                # Recompute critical status
                df['Is_Critical'] = df.apply(is_critical, axis=1)
                df['Is_Closed'] = df[COLS['AVAILABILITY']].apply(is_location_closed)
                df['Status_Emoji'] = df.apply(get_status_emoji, axis=1)

if __name__ == "__main__":
    main()
