"""
ChargeNode Migration Manager - Streamlit App (SIMPLIFIED VERSION)
A modern web interface for managing Account and Functional ID data
"""

import streamlit as st
import pandas as pd
from pathlib import Path
from datetime import datetime
from openpyxl import load_workbook

# ============================================================================
# PAGE CONFIG - MUST BE FIRST!
# ============================================================================
st.set_page_config(
    page_title="ChargeNode Migration Manager",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ============================================================================
# CONSTANTS
# ============================================================================
SHEET_NAME = 'Functional ID_Site info'

# ============================================================================
# HELPER FUNCTIONS
# ============================================================================

def is_location_closed(availability):
    """Check if location is closed"""
    if pd.isna(availability):
        return False
    av_lower = str(availability).lower()
    keywords = ['stängd', 'låst', 'grindar stängda', 'stängt', 'locked', 'closed', 'port stängd']
    return any(keyword in av_lower for keyword in keywords)

def is_critical(row):
    """Check if location is critical (closed without access info)"""
    closed = is_location_closed(row.get('Tillgänglighet', ''))
    no_access = pd.isna(row.get('Access info', '')) or str(row.get('Access info', '')).strip() == ''
    return closed and no_access

def load_excel_file(file_path):
    """Load Excel file"""
    try:
        df = pd.read_excel(file_path, sheet_name=SHEET_NAME, engine='openpyxl')
        return df
    except Exception as e:
        st.error(f"❌ Fel vid laddning: {e}")
        return None

def save_to_excel(df, file_path):
    """Save dataframe back to Excel"""
    try:
        wb = load_workbook(file_path, keep_vba=True)
        ws = wb[SHEET_NAME]
        
        # Get header
        header_row = [cell.value for cell in ws[1]]
        
        # Update rows
        for idx, row in df.iterrows():
            excel_row = idx + 2  # +2 because Excel is 1-indexed and has header
            for col_name in df.columns:
                if col_name in header_row:
                    col_idx = header_row.index(col_name) + 1
                    ws.cell(row=excel_row, column=col_idx).value = row[col_name]
        
        wb.save(file_path)
        return True
    except Exception as e:
        st.error(f"❌ Fel vid sparning: {e}")
        return False

# ============================================================================
# MAIN APP
# ============================================================================

def main():
    # Title
    st.title("⚡ ChargeNode Migration Manager")
    
    # ========================================================================
    # SIDEBAR - FILE LOADING
    # ========================================================================
    with st.sidebar:
        st.header("📁 Ladda fil")
        
        # Method 1: Path input
        st.subheader("OneDrive Sync")
        default_path = r"C:\Users\Niklas\OneDrive - ChargeNode\Master_FINAL_with_MainContact.xlsm"
        excel_path = st.text_input("Filsökväg:", value=default_path)
        
        if st.button("📂 Ladda från OneDrive", type="primary"):
            if Path(excel_path).exists():
                df = load_excel_file(excel_path)
                if df is not None:
                    st.session_state['df'] = df
                    st.session_state['excel_path'] = excel_path
                    st.success(f"✅ Laddad! {len(df)} rader")
                    st.rerun()
            else:
                st.error("❌ Filen finns inte!")
        
        st.divider()
        
        # Method 2: File upload
        st.subheader("Ladda upp fil")
        uploaded = st.file_uploader("Välj Excel-fil", type=['xlsx', 'xlsm'])
        if uploaded:
            temp_path = f"/tmp/{uploaded.name}"
            with open(temp_path, 'wb') as f:
                f.write(uploaded.getbuffer())
            df = load_excel_file(temp_path)
            if df is not None:
                st.session_state['df'] = df
                st.session_state['excel_path'] = temp_path
                st.success(f"✅ Uppladdad! {len(df)} rader")
        
        st.divider()
        
        # Save button
        if st.session_state.get('df') is not None and st.session_state.get('excel_path'):
            if st.button("💾 Spara ändringar", type="primary"):
                if save_to_excel(st.session_state['df'], st.session_state['excel_path']):
                    st.success("✅ Sparat!")
                    st.session_state['last_saved'] = datetime.now()
            
            if st.session_state.get('last_saved'):
                st.caption(f"Senast: {st.session_state['last_saved'].strftime('%H:%M:%S')}")
    
    # ========================================================================
    # MAIN CONTENT
    # ========================================================================
    
    # Check if data loaded
    if st.session_state.get('df') is None:
        st.info("👈 Ladda Excel-fil från sidomenyn")
        st.markdown("""
        ### 📖 Kom igång
        1. Ange sökväg till fil i sidomenyn
        2. Klicka "Ladda från OneDrive"
        3. Appen visar data automatiskt!
        """)
        return
    
    df = st.session_state['df']
    
    # ========================================================================
    # DASHBOARD
    # ========================================================================
    st.header("📊 Dashboard")
    
    col1, col2, col3, col4 = st.columns(4)
    
    with col1:
        accounts = df['Account ID clean'].nunique() if 'Account ID clean' in df.columns else 0
        st.metric("Accounts", f"{accounts:,}")
    
    with col2:
        st.metric("Functional IDs", f"{len(df):,}")
    
    with col3:
        uttag = df['# Uttag '].sum() if '# Uttag ' in df.columns else 0
        st.metric("Uttag", f"{int(uttag):,}")
    
    with col4:
        # Calculate critical
        critical_count = 0
        if 'Tillgänglighet' in df.columns and 'Access info' in df.columns:
            for _, row in df.iterrows():
                if is_critical(row):
                    critical_count += 1
        st.metric("🔴 KRITISKT", critical_count)
    
    st.divider()
    
    # ========================================================================
    # FILTERS
    # ========================================================================
    st.header("🔍 Filter")
    
    # Quick filters
    col1, col2, col3, col4 = st.columns(4)
    
    filter_mode = 'all'
    
    with col1:
        if st.button("🔴 Stängda UTAN Access"):
            filter_mode = 'critical'
    with col2:
        if st.button("🟡 Alla stängda"):
            filter_mode = 'closed'
    with col3:
        if st.button("🟢 Öppna platser"):
            filter_mode = 'open'
    with col4:
        if st.button("⚪ Alla"):
            filter_mode = 'all'
    
    # Search
    search = st.text_input("🔍 Sök", placeholder="Företag, stad, address...")
    
    # Apply filters
    filtered_df = df.copy()
    
    # Quick filter
    if filter_mode == 'critical':
        mask = filtered_df.apply(is_critical, axis=1)
        filtered_df = filtered_df[mask]
    elif filter_mode == 'closed':
        if 'Tillgänglighet' in filtered_df.columns:
            mask = filtered_df['Tillgänglighet'].apply(is_location_closed)
            filtered_df = filtered_df[mask]
    elif filter_mode == 'open':
        if 'Tillgänglighet' in filtered_df.columns:
            mask = ~filtered_df['Tillgänglighet'].apply(is_location_closed)
            filtered_df = filtered_df[mask]
    
    # Search filter
    if search:
        search_cols = ['Företagsnamn', 'Fastighetsnamn', 'Address', 'Stad', 'Namn']
        mask = False
        for col in search_cols:
            if col in filtered_df.columns:
                mask = mask | filtered_df[col].astype(str).str.contains(search, case=False, na=False)
        filtered_df = filtered_df[mask]
    
    st.info(f"Visar {len(filtered_df)} av {len(df)} platser")
    
    st.divider()
    
    # ========================================================================
    # DATA TABS
    # ========================================================================
    tab1, tab2 = st.tabs(["📋 Data", "✏️ Redigera"])
    
    with tab1:
        st.subheader("Data")
        
        # Select columns to show
        show_cols = [
            'D_Location (2).Functional Location Id',
            'Företagsnamn',
            'Fastighetsnamn',
            'Stad',
            'Namn',
            'Email adress',
            'Telefon',
            'Tillgänglighet',
            '# Uttag ',
            'Vecka',
            'Main Contact'
        ]
        
        # Filter to existing columns
        available_cols = [col for col in show_cols if col in filtered_df.columns]
        display_df = filtered_df[available_cols]
        
        st.dataframe(display_df, use_container_width=True, height=500)
    
    with tab2:
        st.subheader("✏️ Redigera Functional ID")
        
        if len(filtered_df) == 0:
            st.warning("Inga platser att visa med nuvarande filter")
            return
        
        # Select row to edit
        func_id_col = 'D_Location (2).Functional Location Id'
        if func_id_col not in filtered_df.columns:
            st.error("Kan inte hitta Functional Location ID kolumn")
            return
        
        func_ids = filtered_df[func_id_col].tolist()
        selected_id = st.selectbox("Välj Functional ID:", func_ids)
        
        if selected_id:
            # Get the row
            row_data = df[df[func_id_col] == selected_id].iloc[0]
            row_idx = df[df[func_id_col] == selected_id].index[0]
            
            # Display non-editable info
            col1, col2 = st.columns(2)
            
            with col1:
                st.markdown("**📍 Platsinfo**")
                if 'Företagsnamn' in row_data:
                    st.text(f"Företag: {row_data['Företagsnamn']}")
                if 'Fastighetsnamn' in row_data:
                    st.text(f"Fastighet: {row_data['Fastighetsnamn']}")
                if 'Address' in row_data:
                    st.text(f"Address: {row_data['Address']}")
                if 'Stad' in row_data:
                    st.text(f"Stad: {row_data['Stad']}")
            
            with col2:
                st.markdown("**⚡ Teknisk data**")
                if '# Uttag ' in row_data:
                    st.text(f"Uttag: {row_data['# Uttag ']}")
                if 'Vecka' in row_data:
                    st.text(f"Vecka: {row_data['Vecka']}")
            
            st.divider()
            
            # Editable fields
            st.markdown("**✏️ Redigera**")
            
            col1, col2 = st.columns(2)
            
            with col1:
                if 'Namn' in df.columns:
                    new_contact = st.text_input(
                        "👤 Kontakt",
                        value=row_data['Namn'] if pd.notna(row_data['Namn']) else ""
                    )
                else:
                    new_contact = None
                
                if 'Email adress' in df.columns:
                    new_email = st.text_input(
                        "📧 Email",
                        value=row_data['Email adress'] if pd.notna(row_data['Email adress']) else ""
                    )
                else:
                    new_email = None
                
                if 'Telefon' in df.columns:
                    new_phone = st.text_input(
                        "📞 Telefon",
                        value=row_data['Telefon'] if pd.notna(row_data['Telefon']) else ""
                    )
                else:
                    new_phone = None
            
            with col2:
                if 'Tillgänglighet' in df.columns:
                    avail_options = ['Öppet utomhus', 'Grindar stängda', 'Garage öppet', 'Låst', 'Port stängd']
                    current_avail = row_data['Tillgänglighet'] if pd.notna(row_data['Tillgänglighet']) else 'Öppet utomhus'
                    if current_avail not in avail_options:
                        avail_options.append(current_avail)
                    new_avail = st.selectbox(
                        "🚪 Tillgänglighet",
                        avail_options,
                        index=avail_options.index(current_avail) if current_avail in avail_options else 0
                    )
                else:
                    new_avail = None
                
                if 'Main Contact' in df.columns:
                    is_main = row_data['Main Contact'] == 'YES' if pd.notna(row_data['Main Contact']) else False
                    new_main = st.checkbox("⭐ Main Contact", value=is_main)
                else:
                    new_main = False
            
            # Access info
            if new_avail and is_location_closed(new_avail):
                st.warning("⚠️ Platsen är stängd - Access info är KRITISKT!")
            
            if 'Access info' in df.columns:
                new_access = st.text_area(
                    "🔑 Access info",
                    value=row_data['Access info'] if pd.notna(row_data['Access info']) else "",
                    height=100
                )
            else:
                new_access = None
            
            # Save button
            if st.button("💾 Spara ändringar för denna plats", type="primary"):
                # Update dataframe
                if new_contact is not None and 'Namn' in df.columns:
                    df.at[row_idx, 'Namn'] = new_contact
                if new_email is not None and 'Email adress' in df.columns:
                    df.at[row_idx, 'Email adress'] = new_email
                if new_phone is not None and 'Telefon' in df.columns:
                    df.at[row_idx, 'Telefon'] = new_phone
                if new_avail is not None and 'Tillgänglighet' in df.columns:
                    df.at[row_idx, 'Tillgänglighet'] = new_avail
                if new_access is not None and 'Access info' in df.columns:
                    df.at[row_idx, 'Access info'] = new_access
                if 'Main Contact' in df.columns:
                    df.at[row_idx, 'Main Contact'] = 'YES' if new_main else ''
                
                st.session_state['df'] = df
                st.success("✅ Ändringar sparade i minnet! Klicka 'Spara ändringar' i sidomenyn för att spara till fil.")

if __name__ == "__main__":
    main()
