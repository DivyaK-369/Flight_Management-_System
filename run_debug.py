import sys
sys.path.append('c:\\Users\\Admin\\Documents\\FlightManagementSystem\\flightairline.py')
import airline_system
import traceback

with open('debug.log', 'w', encoding='utf-8') as f:
    f.write("Logger initialized...\n")
    try:
        f.write("Instantiating UserDashboard...\n")
        app = airline_system.UserDashboard(1, 'Divya K', 'user')
        f.write("UserDashboard instantiated successfully.\n")
        f.write("Updating UserDashboard Tkinter GUI state...\n")
        app.update()
        f.write("UserDashboard updated successfully.\n")
        app.destroy()
        
        f.write("Instantiating AdminDashboard...\n")
        app_admin = airline_system.AdminDashboard(1, 'Administrator', 'admin')
        f.write("AdminDashboard instantiated successfully.\n")
        f.write("Updating AdminDashboard Tkinter GUI state...\n")
        app_admin.update()
        f.write("AdminDashboard updated successfully.\n")
        app_admin.destroy()
    except Exception as e:
        f.write("An exception occurred:\n")
        f.write(traceback.format_exc())
