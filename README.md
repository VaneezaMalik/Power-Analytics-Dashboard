Power Systems Analytics & Intelligence Dashboard

An interactive analytics dashboard for exploring the UK's Future Energy Scenarios (FES) 2025 electricity data. It turns a large, complex dataset into a decision-support tool that lets users compare how electricity demand, peak stress, generation mix and installed capacity evolve across the four FES pathways out to 2050.

Built as an individual engineering project (MEng Electrical & Mechanical Engineering, University of Strathclyde).

What it does

The dashboard is organised into two decision-focused use cases:

Use Case 1 — Demand & Peak Explores electricity demand growth and peak-demand stress across the FES pathways, supporting planners assessing future system load.

Use Case 2 — Generation Mix & Capacity Compares how installed generation capacity and technology mix evolve across pathways to 2050, quantifying the pace of the renewable transition, cross-pathway capacity divergence, and the balance between renewable, dispatchable and storage technologies.

Key features:

Pathway filtering — select any combination of the four FES pathways (Holistic Transition, Electric Engagement, Hydrogen Evolution, Falling Behind) to compare side by side
Year selection — view the system state for any year on the pathway to 2050
Cross-pathway KPI cards — highest/lowest capacity and generation, and the spread between pathways, for the selected year
Interactive time-series charts — total installed capacity and generation output over time
Renewable share metrics — track the renewable proportion of installed capacity
Tech stack
Python
Streamlit — web app framework
Plotly — interactive charts
pandas — data processing
openpyxl — reading the FES Excel workbook
Running it locally
Clone the repository:
bash
   git clone https://github.com/VaneezaMalik/Power-Analytics-Dashboard.git
   cd power-systems-dashboard
(Recommended) create and activate a virtual environment:
bash
   python -m venv .venv
   .venv\Scripts\activate      # Windows
   source .venv/bin/activate   # macOS / Linux
Install the dependencies:
bash
   pip install -r requirements.txt
Run the app:
bash
   streamlit run tab.py

The dashboard opens in your browser at http://localhost:8501.

Data source

Electricity data is taken from the UK Future Energy Scenarios (FES) 2025, published by the National Energy System Operator (NESO). The FES data is publicly available at https://www.neso.energy/future-energy/future-energy-scenarios.

The Excel workbook included in data/ is used solely for this non-commercial academic project, with all credit to NESO as the original source.

Project structure
├── tab.py             # Streamlit application (both use cases)
├── requirements.txt   # Python dependencies
├── data/              # FES 2025 source workbook
└── screenshots/       # Dashboard screenshots
About

Built by Vaneeza Malik as part of the MEng Electrical & Mechanical Engineering programme at the University of Strathclyde. The project focused on making complex power-systems data explorable and comparable, translating a large dataset into clear, decision-relevant visualisations.
