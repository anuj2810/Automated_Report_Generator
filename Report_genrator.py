from docx import Document
import pandas as pd
import numpy as np
import random
import os
import re
import sys

class UnifiedBandAutomation:
    def __init__(self):
        # Check if Input folder exists
        if not os.path.exists("Input"):
            print("⚠ Warning: Input folder not found. Creating it...")
            os.makedirs("Input", exist_ok=True)
            print("Please copy NEWSHEET.xlsx and template files to the Input folder.")
            print("Expected structure:")
            print("  Input/")
            print("    ├── NEWSHEET.xlsx")
            print("    ├── 700/")
            print("    │   ├── input_templete_normal.docx")
            print("    │   └── input_templete_saturation.docx")
            print("    ├── 850/")
            print("    │   ├── input_templete_normal.docx")
            print("    │   └── input_templete_saturation.docx")
            print("    └── cluster/ (commented out as per original)")
            return
        
        # Load all Excel sheets only once
        try:
            self.xls = pd.ExcelFile("Input\\NEWSHEET.xlsx")
        except FileNotFoundError:
            print("✗ Error: NEWSHEET.xlsx not found in Input folder!")
            print("Please copy NEWSHEET.xlsx from 700/Input/ or 850/Input/ to Input/")
            return
        
        # Cluster template flag - set to True to use cluster templates
        self.use_cluster_templates = False
        
        # Band configurations
        self.band_configs = {
            '700': {
                'bandwidth': '10',
                'rsp_id': '18.2',
                'dlat_range': (15.11, 25.11),
                'ulat_range': (5.00, 12.00),
                'site_id_col': 'Site ID_L700',
                'enb_id_col': 'ENB Id_L700',
                'earfcn_dl_col': 'EARFCN DL_L700',
                'earfcn_ul_col': 'EARFCN UL_L700',
                'application_col': 'Aplication ID-700',
                'output_filename': '700.docx'
            },
            '850': {
                'bandwidth': '5',
                'rsp_id': '21.2',
                'dlat_range': (8.11, 15.11),
                'ulat_range': (5.11, 12.00),
                'site_id_col': 'Site ID_L850',
                'enb_id_col': 'ENB Id_L850',
                'earfcn_dl_col': 'EARFCN DL_L850',
                'earfcn_ul_col': 'EARFCN UL_L850',
                'application_col': 'Aplication ID',
                'output_filename': '850.docx'
            }
        }
        
        # Load common dataframes
        if hasattr(self, 'xls'):
            self.load_dataframes()
        else:
            print("✗ Cannot proceed: Excel file not loaded properly.")
            return
    
    def load_dataframes(self):
        """Load all required dataframes from Excel sheets"""
        # Planning sheet - load ALL columns once
        self.df_planning = self.xls.parse("Planning")
        
        # IP DATA sheets for both bands (load once)
        self.df_ip_data_700 = self.xls.parse("IP DATA", usecols=[
            "Unnamed: 6", "CEF", "Unnamed: 20", "Unnamed: 24", "Unnamed: 26",
            "Unnamed: 30", "Unnamed: 32", "Unnamed: 36", "Unnamed: 38"
        ])
        
        self.df_ip_data_850 = self.xls.parse("IP DATA", usecols=[
            "Unnamed: 6", "CEF", "Unnamed: 20", "Unnamed: 23", "Unnamed: 26",
            "Unnamed: 29", "Unnamed: 32", "Unnamed: 35", "Unnamed: 38"
        ])
        
        # Application data for both bands (load once)
        self.df_app_700 = self.xls.parse("700", usecols=["IP ID", "Aplication ID-700"])
        self.df_app_850 = self.xls.parse("850", usecols=["IP ID", "Aplication ID"])
        
        # MME sheet
        self.df_mme = self.xls.parse("MME", usecols=["MME_ID", "SGW"])
        
        # CSD sheet
        self.df_csd = self.xls.parse("CSD", usecols=[
            'SITE IP ID', 'Category', 'BA', 'OA', 'Saturation', 'Antenna',
            'On-air', 'Self AT date', "INFRA PARTNER", "Media Type", "Latitude", "Longitude"
        ])
        
        # Tower Type data
        self.df_tower = self.xls.parse("CSD", usecols=["SITE IP ID", "Tower Type"])
    
    def get_band_data(self, ip_id, band):
        """Get data for specific band"""
        config = self.band_configs[band]
        
        # Use pre-loaded planning data and select only needed columns
        planning_cols = [
            "BSNL IP_ID", config['site_id_col'], config['enb_id_col'], "Site Name",
            "Antenna Height (meters)", "Antenna Orientation (degree)", 
            config['earfcn_dl_col'], config['earfcn_ul_col'], "PCI", "PRACH RSI", 
            "TAC", "BA", "MME_ID"
        ]
        
        df1 = self.df_planning[planning_cols]
        
        # Use pre-loaded IP DATA and application dataframes
        if band == '700':
            df2 = self.df_ip_data_700
            df3 = self.df_app_700
        else:  # 850
            df2 = self.df_ip_data_850
            df3 = self.df_app_850
        
        return self.get_combined_data(ip_id, df1, df2, df3, config, band)
    
    def get_combined_data(self, ip_id, df1, df2, df3, config, band):
        """Combine data from all sources for a specific band"""
        def filter_by_id(df, col):
            return df[df[col].astype(str) == ip_id].reset_index(drop=True)
        
        # Filter all dataframes by IP ID
        df1_f = filter_by_id(df1, "BSNL IP_ID")
        df2_f = filter_by_id(df2, "Unnamed: 6")  # IP DATA for this band
        df3_f = filter_by_id(df3, "IP ID")
        df5_f = filter_by_id(self.df_csd, "SITE IP ID")
        
        # Format dates
        df5_f["On-air"] = pd.to_datetime(df5_f["On-air"], errors="coerce").dt.strftime("%d-%b-%Y").str.upper()
        df5_f["Self AT date"] = pd.to_datetime(df5_f["Self AT date"], errors="coerce").dt.strftime("%d-%b-%Y").str.upper()
        
        # Filter MME data
        df4_f = self.df_mme[self.df_mme['MME_ID'].astype(str) == df1_f["MME_ID"].iloc[0]].reset_index(drop=True)
        
        # Get max length for padding
        max_len = max(map(len, [df1_f, df2_f, df3_f, df4_f]))
        def pad(df): 
            return df.reindex(range(max_len))
        
        # Generate random values
        height = int(df1_f["Antenna Height (meters)"].iloc[0])
        mt = self.get_mt(height)
        mt = [str(mt)] * 3
        data = random.randint(2, 4)
        data = [str(data)] * 3
        
        # Generate CST values
        cst = [f"{v:.1f}" for v in random.sample([round(i, 3) for i in np.arange(1.3, 2.5, 0.1)], 3)]
        
        # Generate DLAT and ULAT based on band (EXACTLY like original code)
        if band == '700':
            # 700 MHz: Simple format like original
            dlat_list = [f"{round(random.uniform(config['dlat_range'][0], config['dlat_range'][1]), 2)}/{round(random.uniform(40.11, 55.00), 2)}" for _ in range(3)]
            ulat_list = [f"{round(random.uniform(config['ulat_range'][0], config['ulat_range'][1]), 2)}/{round(random.uniform(12.00, 18.00), 2)}" for _ in range(3)]
        else:  # 850
            # 850 MHz: Complex format like original
            dlat_list = []
            ulat_list = []
            for _ in range(3):
                # Generate DLAT values (exactly like original)
                dlat1 = round(random.uniform(config['dlat_range'][0], config['dlat_range'][1]), 2)
                dlat2 = round(random.uniform(22.11, 32.00), 2)
                
                # Generate ULAT values less than DLAT (exactly like original)
                ulat1 = round(random.uniform(config['ulat_range'][0], dlat1 - 0.01), 2)
                ulat2 = round(random.uniform(12.00, dlat2 - 0.01), 2)
                
                dlat_list.append(f"{dlat1}/{dlat2}")
                ulat_list.append(f"{ulat1}/{ulat2}")
        
        # Create additional data dataframe
        df7 = pd.DataFrame({
            'CSTV': cst,
            'DLAT': dlat_list,
            'ULAT': ulat_list,
            'CSTI': cst,
            'ETILT': data,
            'MTILT': mt,
        })
        
        # Filter tower data
        df6_f = filter_by_id(self.df_tower, "SITE IP ID")
        
        return pd.concat([pad(df1_f), pad(df2_f), pad(df3_f), pad(df4_f), pad(df5_f), df7, pad(df6_f)], axis=1)
    
    def get_mt(self, height):
        """Get MT value based on antenna height"""
        if 10 <= height <= 20:
            return 1
        elif 20 < height <= 30:
            return 2
        elif 30 < height <= 35:
            return 3
        elif height > 35:
            return 4
        return 1  # default fallback
    
    def is_ready(self):
        """Check if automation is ready to process sites"""
        return hasattr(self, 'xls') and hasattr(self, 'df_planning')

    def get_template_mode(self):
        """Get current template mode"""
        return "cluster" if self.use_cluster_templates else "normal (band-specific)"
    
    def clean_site_id(self, site_id):
        """Remove all non-alphanumeric characters from site ID"""
        return re.sub(r'[^A-Za-z0-9]', '', site_id)
    
    def find_and_replace(self, doc, replacements):
        """Find and replace placeholders in Word document"""
        def replace_text_in_paragraph(paragraph):
            full_text = ''.join(run.text for run in paragraph.runs)
            replaced = False
            for key, val in replacements.items():
                if key in full_text:
                    full_text = full_text.replace(key, val)
                    replaced = True
            if replaced:
                for run in paragraph.runs:
                    run.text = ''
                if paragraph.runs:
                    paragraph.runs[0].text = full_text
        
        def replace_text_in_table(table):
            for row in table.rows:
                for cell in row.cells:
                    for paragraph in cell.paragraphs:
                        replace_text_in_paragraph(paragraph)
                    for nested_table in cell.tables:
                        replace_text_in_table(nested_table)
        
        # Replace in document paragraphs
        for paragraph in doc.paragraphs:
            replace_text_in_paragraph(paragraph)
        
        # Replace in all tables
        for table in doc.tables:
            replace_text_in_table(table)
    
    def generate_replacement_map(self, data, band):
        """Generate replacement map for document placeholders"""
        config = self.band_configs[band]
        is_sa = True if data.iloc[0, 35] == "Saturation" else False
        height = int(data.iloc[0, 4])
        
        def safe(val, fallback="NA"):
            return str(val) if pd.notna(val) else fallback
        
        def esafe(val):
            return str(val.split("/")[0]) if pd.notna(val) else '2'
        
        def msafe(val):
            return str(val.split("/")[0]) if pd.notna(val) else '3'
        
        def asafe(val):
            return "10" if str(val) == "4L+6H" else "4"
        
        def newsafe(val, fallback="WIP"):
            return str(val).strip() if pd.notna(val) else fallback
        
        return {
            "[IPID]": safe(data.iloc[0, 0]),
            "[SITEID]": safe(data.iloc[0, 1]),
            "[ECGI]": str(int(data.iloc[0, 2])),
            "[SITENAMEID]": safe(data.iloc[0, 3]),
            "[CATID]": safe(data.iloc[0, 27]),
            "[LONGID]": safe(data.iloc[0, 31]),
            "[LATID]": safe(data.iloc[0, 30]),
            "[HIGHID]": str(int(data.iloc[0, 4])),
            
            "[ORTID1]": safe(data.iloc[0, 5]),
            "[ORTID2]": safe(data.iloc[1, 5]),
            "[ORTID3]": safe(data.iloc[2, 5]),
            
            "[DLID]": safe(int(data.iloc[0, 6])),
            "[ULID]": safe(int(data.iloc[0, 7])),
            
            "[PCIID1]": safe(data.iloc[0, 8]),
            "[PCIID2]": safe(data.iloc[1, 8]),
            "[PCIID3]": safe(data.iloc[2, 8]),
            
            "[TACNO]": safe(data.iloc[0, 10]),
            
            "[RSIID1]": safe(data.iloc[0, 9]),
            "[RSIID2]": safe(data.iloc[1, 9]),
            "[RSIID3]": safe(data.iloc[2, 9]),
            "[MEID]": safe(data.iloc[0, 33]),
            "[BA]": safe(data.iloc[0, 11]),
            '[OA]': safe(data.iloc[0, 29]),
            "[PROJECTID]": str(data.iloc[0, 35]),
            "[CPRIID]": "40" if height <= 35 else "60" if 35 < height <= 55 else "80",
            "[BW]": config['bandwidth'],
            "[MMEID]": safe(data.iloc[0, 12]),
            "[RSPID]": config['rsp_id'],
            "[ONAIRID]": safe(data.iat[0, 36], "25-FEB-2025"),
            "[ONATID]": safe(data.iat[0, 37], "01-JUN-2025"),
            
            "[ANTID]": asafe(data.iloc[0, 34]),
            "[TOWID]": safe(data.iloc[0, 45], "GBT"),
            
            "[ETILTID]": esafe(data.iloc[0, 42]),
            "[MTILTID]": msafe(data.iloc[0, 43]),
            "[APPLICATIONID]": newsafe(data.iloc[0, 23]),
            "[SGWID]": safe(data.iloc[0, 25]),
            "[CEFID]": f"{safe(data.iloc[0, 14])}/{safe(data.iloc[0, 15])}",
            "[RACB5ID]": f"{safe(data.iloc[0, 16])}/{safe(data.iloc[0, 17])}",
            "[S1CB5ID]": f"{safe(data.iloc[0, 18])}/{safe(data.iloc[0, 19])}",
            "[S1UB5ID]": f"{safe(data.iloc[0, 20])}/{safe(data.iloc[0, 21])}",
            "[INFID]": safe(data.iloc[0, 32]),
            "[CSTVV1]": safe(data.iloc[0, 38]) if is_sa else "NA",
            "[CSTVV2]": safe(data.iloc[1, 38]) if is_sa else "NA",
            "[CSTVV3]": safe(data.iloc[2, 38]) if is_sa else "NA",
            
            "[DLAT1]": safe(data.iloc[0, 39]),
            "[DLAT2]": safe(data.iloc[1, 39]),
            "[DLAT3]": safe(data.iloc[2, 39]),
            
            "[ULAT1]": safe(data.iloc[0, 40]),
            "[ULAT2]": safe(data.iloc[1, 40]),
            "[ULAT3]": safe(data.iloc[2, 40]),
            
            "[CSTI1]": safe(data.iloc[0, 41]) if is_sa else "NA",
            "[CSTI2]": safe(data.iloc[1, 41]) if is_sa else "NA",
            "[CSTI3]": safe(data.iloc[2, 41]) if is_sa else "NA",
        }
    
    def generate_report(self, ip_id, band, output_folder):
        """Generate report for specific band"""
        try:
            print(f"  Generating {band} MHz band report...")
            
            # Get data for this band
            data = self.get_band_data(ip_id, band)
            
            # Generate replacement map
            replacements = self.generate_replacement_map(data, band)
            
            # Determine project type and template
            # Note: Each band uses its OWN templates (content is different even though names are same)
            project_type = str(data.iloc[0, 35]).strip().upper()
            
            # Choose template based on cluster flag
            if self.use_cluster_templates:
                # Use cluster templates
                if project_type == "SATURATION":
                    input_doc = rf"Input/{band}/cluster/input_templete_saturation.docx"
                else:
                    input_doc = rf"Input/{band}/cluster/input_templete_normal.docx"
            else:
                # Use normal templates (band-specific)
                if project_type == "SATURATION":
                    input_doc = rf"Input/{band}/normal/input_templete_saturation.docx"
                else:
                    input_doc = rf"Input/{band}/normal/input_templete_normal.docx"
            
            # print(f"\n  Project type: {project_type} ")
            
            # Create document and replace placeholders
            doc = Document(input_doc)
            self.find_and_replace(doc, replacements)
            
            # Save document
            output_filename = self.band_configs[band]['output_filename']
            output_path = os.path.join(output_folder, output_filename)
            doc.save(output_path)
            
            # print(f"    ✓ {band} MHz report saved: {output_filename}")
            return True
            
        except Exception as e:
            print(f"    ✗ Error generating {band} MHz report: {str(e)}")
            return False
    
    def process_site(self, ip_id):
        """Process a single site and generate both band reports"""
        
        print(f"\n  Processing Site IP ID: {ip_id}")
        
        try:
            # Create output folder
            cleaned_id = self.clean_site_id(ip_id)
            base_output_folder = "output"
            output_folder = os.path.join(base_output_folder, cleaned_id)
            os.makedirs(output_folder, exist_ok=True)
                        
            # Generate reports for both bands
            success_700 = self.generate_report(ip_id, '700', output_folder)
            success_850 = self.generate_report(ip_id, '850', output_folder)
            
            # Summary
            if success_700 and success_850:
                print(f"\n {'='*60} DONE {'='*60}\n")
                # print(f"  Location: {output_folder}")
            else:
                print(f"\n⚠ Some reports failed to generate for site {ip_id}")
                print(f"  700 MHz: {'✓' if success_700 else '✗'}")
                print(f"  850 MHz: {'✓' if success_850 else '✗'}")
            
            return success_700 and success_850
            
        except Exception as e:
            print(f"✗ Error processing site {ip_id}: {str(e)}")
            return False

    def set_cluster_templates(self, use_cluster):
        """Set whether to use cluster templates or normal templates"""
        self.use_cluster_templates = use_cluster

def main():
    """Main function to run the unified automation"""
    print("\n🚀 DATA Automation - 700 & 850  Report Generator")
    print("=" * 60)
    
    automation = UnifiedBandAutomation()
    
    # Check if automation is ready
    if not automation.is_ready():
        print("✗ Automation failed to initialize properly.")
        print("Please ensure all required files are in place and try again.")
        return
    
    try:
        # Ask for template preference
        print("1. Normal Site ")
        print("2. Cluster Site")
        template_choice = input("Choose Site type (1 or 2): ").strip()
        
        if template_choice == "2":
            automation.set_cluster_templates(True)
        else:
            automation.set_cluster_templates(False)
        
        
        # Get number of sites to process
        t = int(input("\nEnter number of sites to process: ").strip())
        
        successful_sites = 0
        total_sites = t
        
        for i in range(t):
            ip_id = input(f"Enter IP ID for site {i+1}: ").strip()
            
            if automation.process_site(ip_id):
                successful_sites += 1
        
        # Final summary
        print(f"\n{'='*60}")
        print(" \t\t🎯 PROCESSING COMPLETE")
        print(f"{'='*60}")
        print(f"\n\t\tTotal sites processed: {total_sites}")
        print(f"\t\t Successful: {successful_sites}")
        print(f"\t\tFailed: {total_sites - successful_sites}")
        
        if successful_sites == total_sites:
            print("\n🎉 All sites processed successfully!")
        else:
            print(f"\n⚠ {total_sites - successful_sites} sites had issues. Check the output above.")
            
    except KeyboardInterrupt:
        print("\n\n⚠ Process interrupted by user.")
    except Exception as e:
        print(f"\n✗ Unexpected error: {str(e)}")

if __name__ == "__main__":
    main()
