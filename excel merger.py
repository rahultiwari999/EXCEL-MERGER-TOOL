import os
import pandas as pd

folder_path = r"C:\Users\Amar\Desktop\FINALRAMJI"   # <- apna folder path
output_file = os.path.join(folder_path, "Ram Ji Sharma_AA TO GHA NO-01.xlsx")

all_data = []
first_file = True  # pehli file ke liye flag

# Files ko order me process karne ke liye sorted use karo
for file in sorted(os.listdir(folder_path)):
    if (file.endswith(".xlsx") or file.endswith(".xls")) and not file.startswith("~$") and file != "Ram Ji Sharma_AA TO GHA NO-01.xlsx":
        file_path = os.path.join(folder_path, file)
        try:
            df = pd.read_excel(file_path, header=None, engine="openpyxl")

            if first_file:
                # Pehli file: header + data dono lena hai
                all_data.append(df)
                first_file = False
            else:
                # Baaki files: sirf data (pehli row skip karke)
                if len(df) > 1:
                    all_data.append(df.iloc[1:].reset_index(drop=True))

        except Exception as e:
            print(f"⚠️ Error reading {file}: {e}")

# Sabhi data ko ek saath jod do
if all_data:
    final_df = pd.concat(all_data, ignore_index=True)
    final_df.to_excel(output_file, index=False, header=False)
    print(f"✅ Merged file saved with {len(final_df)} rows → {output_file}")
else:
    print("❌ No valid Excel files found in the folder.")
