# 🛢️ **OFM Production & Injection Analysis Project**

> _A complete end-to-end workflow for oil field monitoring using Schlumberger OFM, MS Access, Excel, and Python automation._

---

## 📌 Project Overview

A comprehensive demonstration of a digital oil field workflow using **Schlumberger OFM (Oil Field Manager)**.  
This project integrates **data management**, **visualization**, and **automation** to showcase how modern data engineering supports **production optimization**.

- **Data Source:** AI-generated simulated dataset (2017–2023)  
- **Primary Tool:** Schlumberger OFM  
- **Supporting Tools:** MS Access, Excel, Python  

---

## 🎯 Objectives

✔️ Build an integrated database connecting production, injection, and well header data.  
✔️ Create visual dashboards for field and well performance.  
✔️ Develop time-dependent animations of field dynamics.  
✔️ Implement a Python script for automated daily updates (real-time visualization).

---

## 🛠️ Workflow

1. **Data Preparation** – Clean and organize simulated datasets in Excel.  
2. **Database Construction** – Create a relational MS Access database linking all tables.  
3. **OFM Integration** – Connect Access data to OFM for advanced visualization.  
4. **Visualization & Analysis** – Generate static and dynamic plots for production and injection performance.  
5. **Automation** – Execute the Python script for automatic database refresh.

---

## 📊 Visualizations

### 1️⃣ **Field Layout Map**
![Base_map](output/Base_map.png)

📍 *Comment:*  
Displays spatial distribution of 8 production wells and 4 injection wells.  
Provides insight into well spacing, drainage patterns, and injection coverage efficiency.


---

### 2️⃣ **Daily Oil Production – Fieldwide Trend**
![daily_prod](output/daily_prod_analysis.png)

📈 *Comment:*  
This visualization presents the temporal variation of daily oil production aggregated across all producing wells.  
The curve highlights fluctuations in operational performance, enabling quick identification of production peaks, declines, and stabilization periods.  


---

### 3️⃣ **Individual Well Performance Profiles**
![individual_prod_well](output/Individual_well_analysis.png)

🛢️ *Comment:*  
This analysis illustrates production behavior on a well-by-well basis, showcasing the variability in performance among individual producers.  


---

### 4️⃣ **Injection System Efficiency**
![Inj_analysis](<output/Injection_System Efficiency.png>)
💧 *Comment:*  
Historical data tracking water injection volume and tubing head pressure  for individual well. Used to analyze injection system efficiency

---

### 5️⃣ **Cumulative Oil Production Evolution**
![Cum_oil](output/CumOil.-ezgif.com-optimize.gif)
*Full video available via [this link](videos/CUM_oil.mp4).*
📊 *Comment:*  
This animation demonstrates the cumulative growth of oil production throughout the development period. The smooth upward trend indicates stable field performance.  


---

### 6️⃣ **Cumulative Oil vs Water Production**
![CUM_oil,CUM_water](output/CumOil.CumWater-ezgif.com-video-to-gif-converter.gif)
*Full video available via [this link](videos/Cum_Oil_Cum_Water.mp4).*
🌊 *Comment:*  
This visualization shows the concurrent evolution of cumulative oil and water production.  
The widening gap between the curves reveals increasing water production over time, indicating water encroachment and the maturing stage of field development.  
OFM enables such comparative analyses to evaluate waterflood performance and forecast recovery potential.
 

---

### 7️⃣ **Water Cut Evolution**
![water_cut](output/Wc-ezgif.com-video-to-gif-converter.gif)
*Full video available via [this link](videos/Wc2.mp4).*
💦 *Comment:*  
This animation illustrates the spatial and temporal evolution of water cut across the field from 2017 onward.Such grid maps in OFM are instrumental for diagnosing sweep efficiency, identifying early water breakthrough, and optimizing injection strategies.


---

### 8️⃣ **Combined Oil Rate & Water Cut Trends**
![Daily_oil_rate_WC](output/Daily.OilRateWaterCutTime25Step-ezgif.com-video-to-gif-converter.gif)
*Full video available via [this link](videos/Daily_Oil_Rate_Water_Cut.mp4).*
⚙️ *Comment:*  
This dynamic plot integrates daily oil rate and water cut evolution on a single timeline.  
The inverse correlation between declining oil rate and rising water cut visualizes the onset of water dominance in production.  
These trend combinations in OFM provide valuable insights for production optimization and early detection of performance degradation.


---
### 9️⃣ Cumulative Water Injection Dynamics
![WC_surface](output/Cum_Inj_Map-ezgif.com-video-to-gif-converter.gif)
*Full video available via [this link](videos/Cum_Inj_Map.mp4).*

💦 *Comment:* 
This animation demonstrates the cumulative water injection distribution across the field over time.
It visualizes injection front propagation and highlights the areas of highest injection activity.


💬 *Final Note on Analysis:*  
Beyond these visualizations, **OFM** enables a wide spectrum of analytical workflows — from well-level decline diagnostics and performance forecasting to field-wide pattern analysis and automated report generation.  
This project highlights only the representative portion of these capabilities, focusing on the end-to-end data workflow, visualization logic, and automation process.



---

## 🔧 Automation Script — `data_refresh.py`

🧠 *Comment:*  
Automates daily updates of production and injection data for the OFM project, ensuring that all visualizations display the latest field information.

### **Key Functionalities**
- ✅ **System Pre-Check:** Detects open Access or Excel instances to prevent database lock errors.  
- 🔁 **Excel Data Refresh:** Updates and saves latest datasets automatically.  
- 🧩 **Incremental Import:** Loads only new daily records into the Access database (`daily_prod`, `daily_inj`).  
- 🧾 **Logging:** Writes detailed time-stamped logs to `update_log.txt`.  

This automation eliminates manual work and maintains **real-time data synchronization** between field inputs and visualization dashboards.

[python_script](input/data_refresh.py)

---

## 🚀 How to Run

1. Ensure all project files are in the same directory:
   - `OFM_project.accdb`
   - `data_refresh.py`
   - `.ofm` project file
2. Open the OFM project — all linked dashboards will auto-refresh.
3. Run the automation script:

```bash
python data_refresh.py
