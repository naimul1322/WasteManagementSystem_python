from openpyxl import load_workbook, Workbook
from datetime import datetime

# Waste class
class Waste:
    def __init__(self, waste_id, waste_type, description):
        self.waste_id = waste_id
        self.waste_type = waste_type 
        self.description = description

    def display(self):
        print(f"Waste ID: {self.waste_id}, Type: {self.waste_type}, Description: {self.description}")


# CollectionSchedule class
class CollectionSchedule:
    def __init__(self, schedule_id, waste, collection_date, location):
        self.schedule_id = schedule_id
        self.waste = waste
        self.collection_date = collection_date
        self.location = location

    def display(self):
        print(f"Schedule ID: {self.schedule_id}, Waste: {self.waste.waste_id}, Date: {self.collection_date}, Location: {self.location}")


# WasteCollector class
class WasteCollector:
    def __init__(self, collector_id, name):
        self.collector_id = collector_id
        self.name = name
        self.assigned_routes = []

    def assign_route(self, schedule):
        self.assigned_routes.append(schedule)

    def display(self):
        print(f"Collector ID: {self.collector_id}, Name: {self.name}")
        for waste in self.assign_route:
            print(f"- route : {self.schedule_id}")

# WasteManagementSystem class
class WasteManagementSystem:
    def __init__(self, excel_file):
        self.excel_file = excel_file
        self.wastes = []
        self.schedules = []
        self.collectors = []

        # Load or initialize data
        self.initialize_workbook()
        self.load_data()

    def initialize_workbook(self):
        # Create a new workbook with required sheets if the file doesn't exist
        wb = Workbook()
        if "Wastes" not in wb.sheetnames:
            wb.create_sheet("Wastes")
        if "Schedules" not in wb.sheetnames:
            wb.create_sheet("Schedules")
        if "Collectors" not in wb.sheetnames:
            wb.create_sheet("Collectors")
        wb.save(self.excel_file)

    def load_data(self):
        # Load data from the workbook
        wb = load_workbook(self.excel_file)
        ws_wastes = wb["Wastes"]
        ws_schedules = wb["Schedules"]
        ws_collectors = wb["Collectors"]

        # Load wastes
        for row in ws_wastes.iter_rows(min_row=2):
            self.wastes.append(Waste(*row))

        # Load schedules
        for row in ws_schedules.iter_rows(min_row=2):
            waste = next((w for w in self.wastes if w.waste_id == row[1]), None)
            self.schedules.append(CollectionSchedule(row[0], waste, row[2], row[3]))

        # Load collectors
        for row in ws_collectors.iter_rows(min_row=2):
            collector = WasteCollector(row[0], row[1])
            self.collectors.append(collector)

    def save_data(self):
        # Save data to the workbook
        wb = Workbook()
        ws_wastes = wb.create_sheet("Wastes")
        ws_schedules = wb.create_sheet("Schedules")
        ws_collectors = wb.create_sheet("Collectors")

        # Save wastes
        ws_wastes.append(["Waste ID", "Type", "Description"])
        for waste in self.wastes:
            ws_wastes.append([waste.waste_id, waste.waste_type, waste.description])

        # Save schedules
        ws_schedules.append(["Schedule ID", "Waste ID", "Collection Date", "Location"])
        for schedule in self.schedules:
            ws_schedules.append([schedule.schedule_id, schedule.waste.waste_id, schedule.collection_date, schedule.location])

        # Save collectors
        ws_collectors.append(["Collector ID", "Name"])
        for collector in self.collectors:
            ws_collectors.append([collector.collector_id, collector.name])

        wb.save(self.excel_file)


# Menu System
def main():
    system = WasteManagementSystem("waste_management.xlsx")

    while True:
        print("\nWelcome to the Waste Management System!")
        print("1. Add Waste Type")
        print("2. Schedule Collection")
        print("3. Assign Collector")
        print("4. View Collection Schedules")
        print("5. Exit")
        choice = input("Choose an option: ")

        if choice == "1":
            waste_id = input("Enter Waste ID: ")
            waste_type = input("Enter Waste Type (Organic/Recyclable/Hazardous): ")
            description = input("Enter Description: ")
            system.wastes.append(Waste(waste_id, waste_type, description))
            print("Waste type added successfully!")

        elif choice == "2":
            schedule_id = input("Enter Schedule ID: ")
            waste_id = input("Enter Waste ID: ")
            waste = next((w for w in system.wastes if w.waste_id == waste_id), None)
            collection_date = input("Enter Collection Date (YYYY-MM-DD): ")
            location = input("Enter Location: ")
            system.schedules.append(CollectionSchedule(schedule_id, waste, collection_date, location))
            print("Collection scheduled successfully!")

        elif choice == "3":
            collector_id = input("Enter Collector ID: ")
            name = input("Enter Collector Name: ")
            schedule_id = input("Enter Schedule ID to assign: ")
            schedule = next((s for s in system.schedules if s.schedule_id == schedule_id), None)
            collector = next((c for c in system.collectors if c.collector_id == collector_id), None)
            if not collector:
                collector = WasteCollector(collector_id, name)
                system.collectors.append(collector)
            collector.assign_route(schedule)
            print("Collector assigned successfully!")

        elif choice == "4":
            for schedule in system.schedules:
                schedule.display()

        elif choice == "5":
            system.save_data()
            print("Exiting... Goodbye!")
            break

        else:
            print("Invalid choice. Try again.")


if __name__ == "__main__":
    main()
