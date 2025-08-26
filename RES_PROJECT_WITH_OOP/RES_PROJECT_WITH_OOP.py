import os
import csv
from openpyxl import Workbook

class RES():
    def __init__(self, kW, source):
        self.kW = kW
        self.source = source

    def describe(self):
        return f"{self.kW} kW ({self.source})"

    def total_energy(self):
        # Calculated based on efficiency percentage, default is 100%
        return self.kW

class Wind_Turbine(RES):
    def __init__(self, kW, source, wings=True):
        super().__init__(kW, source)
        self.percentage = 30
        self.wings = wings
        self.maintenance_cost = 2000

    def describe(self):
        return f"{self.kW} kW from {self.source} produced via wings {self.wings}"

    def total_energy(self, hours=24):
        return self.kW * self.percentage * hours / 100

    def total_profit(self, price_per_kWh=8, hours=24):
        return (self.kW * self.percentage * hours / 100) * price_per_kWh

    def profit_net(self, hours=24, price_per_kWh=8):
        return self.total_profit(hours, price_per_kWh) - self.maintenance_cost

class Photovoltaics(RES):
    def __init__(self, kW, source, panels=True):
        super().__init__(kW, source)
        self.percentage = 25
        self.panels = panels
        self.maintenance_cost = 2000

    def describe(self):
        return f"{self.kW} kW from {self.source} produced via panels {self.panels}"

    def total_energy(self, hours=24):
        return self.kW * self.percentage * hours / 100

    def total_profit(self, price_per_kWh=9, hours=24):
        return (self.kW * self.percentage * hours / 100) * price_per_kWh

    def profit_net(self, hours=24, price_per_kWh=9):
        return self.total_profit(hours, price_per_kWh) - self.maintenance_cost

class Hydroelectric(RES):
    def __init__(self, kW, source, propeller=True):
        super().__init__(kW, source)
        self.percentage = 90
        self.propeller = propeller
        self.maintenance_cost = 2000

    def describe(self):
        return f"{self.kW} kW from {self.source} produced via propeller {self.propeller}"

    def total_energy(self, hours=24):
        return self.kW * self.percentage * hours / 100

    def total_profit(self, price_per_kWh=10, hours=24):
        return (self.kW * self.percentage * hours / 100) * price_per_kWh

    def profit_net(self, hours=24, price_per_kWh=10):
        return self.total_profit(hours, price_per_kWh) - self.maintenance_cost


# Function that takes a list of units and calculates the total energy
def total_system_energy(sources):
    total = 0
    for source in sources:
        energy = source.total_energy()
        print(f"{source.__class__.__name__} contributes {energy:.2f} kW")
        total += energy
    print(f"\nTOTAL ENERGY of the system: {total:.2f} kW")
    return total

# Function that takes a list of units and calculates the total profit
def total_system_profit(sources):
    total = 0
    for source in sources:
        profit = source.total_profit()
        print(f"{source.__class__.__name__} contributes {profit:.2f} €")
        total += profit
    print(f"\nTOTAL PROFIT of the system: {total:.2f} €")
    return total

# Function that takes a list of units and calculates the total net profit
def total_profit_net(sources):
    total = 0
    for source in sources:
        profit_net = source.profit_net()
        print(f"{source.__class__.__name__} contributes {profit_net:.2f} €")
        total += profit_net
    print(f"\nTOTAL NET PROFIT of the system: {total:.2f} €")
    return total

# Function that takes a list of units and calculates the total maintenance cost
def total_maintenance_cost(sources):
    total = 0
    for source in sources:
        cost = source.maintenance_cost
        print(f"{source.__class__.__name__} maintenance cost: {cost:.2f} €")
        total += cost
    print(f"\nTOTAL MAINTENANCE COST: {total:.2f} €")
    return total


w1 = Wind_Turbine(1000, "Wind")
p1 = Photovoltaics(800, "Sun")
h1 = Hydroelectric(1200, "Water")

print(w1.describe())  # 1000 kW from Wind (produced via wings)
print(p1.describe())  # 800 kW from Sun (produced via panels)
print(h1.describe())  # 1200 kW from Water (produced via propeller)

# Grouping all sources
all_sources = [w1, p1, h1]

# Calculate total energy
total_system_energy(all_sources)
# Calculate total profit
total_system_profit(all_sources)
# Calculate total net profit
total_profit_net(all_sources)
# Calculate total maintenance cost
total_maintenance_cost(all_sources)

# --- CSV EXPORT (commented out) ---
# def export_to_csv(sources, filename="energy_report.csv", hours=24):
#     with open(filename, mode='w', newline='') as file:
#         writer = csv.writer(file)
#         writer.writerow([
#             'Type', 'Description', 'Energy (kWh)', 'Profit (€)', 'Maintenance (€)', 'Net Profit (€)'
#         ])
#         for source in sources:
#             energy = source.total_energy(hours)
#             if isinstance(source, Wind_Turbine):
#                 profit = source.total_profit(hours=hours, price_per_kWh=8)
#                 net = source.profit_net(hours=hours, price_per_kWh=8)
#             elif isinstance(source, Photovoltaics):
#                 profit = source.total_profit(hours=hours, price_per_kWh=9)
#                 net = source.profit_net(hours=hours, price_per_kWh=9)
#             elif isinstance(source, Hydroelectric):
#                 profit = source.total_profit(hours=hours, price_per_kWh=10)
#                 net = source.profit_net(hours=hours, price_per_kWh=10)
#             else:
#                 profit = net = 0
#
#             writer.writerow([
#                 source.__class__.__name__,
#                 source.describe(),
#                 f"{energy:.2f}",
#                 f"{profit:.2f}",
#                 f"{source.maintenance_cost:.2f}",
#                 f"{net:.2f}"
#             ])
#
#     print(f"\n Data successfully exported to '{filename}'")


# --- Excel Export ---
def export_to_excel(sources, filename="energy_report.xlsx", hours=24):
    wb = Workbook()
    ws = wb.active
    ws.title = "Energy Report"

    # Headers
    ws.append([
        'Type', 'Description', 'Energy (kWh)', 'Profit (€)', 'Maintenance (€)', 'Net Profit (€)'
    ])

    for source in sources:
        energy = source.total_energy(hours)
        if isinstance(source, Wind_Turbine):
            profit = source.total_profit(hours=hours, price_per_kWh=8)
            net = source.profit_net(hours=hours, price_per_kWh=8)
        elif isinstance(source, Photovoltaics):
            profit = source.total_profit(hours=hours, price_per_kWh=9)
            net = source.profit_net(hours=hours, price_per_kWh=9)
        elif isinstance(source, Hydroelectric):
            profit = source.total_profit(hours=hours, price_per_kWh=10)
            net = source.profit_net(hours=hours, price_per_kWh=10)
        else:
            profit = net = 0

        ws.append([
            source.__class__.__name__,
            source.describe(),
            round(energy, 2),
            round(profit, 2),
            round(source.maintenance_cost, 2),
            round(net, 2)
        ])

    wb.save(filename)
    print(f"\n Excel file successfully saved as: '{filename}'")


# Export to Excel
export_to_excel(all_sources, filename="energy_report.xlsx", hours=24)
