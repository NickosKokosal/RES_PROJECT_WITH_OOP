# Renewable Energy Systems — OOP Simulation (Python)

![Python](https://img.shields.io/badge/Python-3.8%2B-blue)
![Domain](https://img.shields.io/badge/Domain-Renewable%20Energy-brightgreen)
![Output](https://img.shields.io/badge/Export-Excel%20(xlsx)-informational)
![Status](https://img.shields.io/badge/Status-Active-success)

This repository demonstrates an **Object-Oriented Programming (OOP)** approach to model **Renewable Energy Sources (RES)** in Python.  
It includes base and derived classes for **Wind Turbines**, **Photovoltaics**, and **Hydroelectric** plants, and provides simple methods to compute **energy production**, **gross profit**, **net profit**, and **maintenance costs**.  
Results can be exported to **Excel** for reporting/analysis.

---

# Key Features
- Clean OOP design: base class `RES` and derived classes:
  - `Wind_Turbine`
  - `Photovoltaics`
  - `Hydroelectric`
- Methods per source:
  - `total_energy(hours)`  
  - `total_profit(price_per_kWh, hours)`  
  - `profit_net(price_per_kWh, hours)`  
- System-level aggregations:
  - `total_system_energy(sources)`
  - `total_system_profit(sources)`
  - `total_profit_net(sources)`
  - `total_maintenance_cost(sources)`
- **Excel export** via `openpyxl`: `export_to_excel(sources, filename, hours)`

---


