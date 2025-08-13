import tkinter as tk
from tkinter import filedialog, messagebox
import os
import pandas as pd
from win32com.client import Dispatch
import pythoncom
import sys
#path to synergi scripts
SEL_LOCATION = r"C:\Users\mkreege\Documents\DNVGL\Synergi Electric\6\Scripts"
sys.path.insert(0, SEL_LOCATION)
import SELib
import time
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from tkinter import Toplevel, Label
class SynergiApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.warehouse_file = r"C:\Users\mkreege\Desktop\My Syngeri Models\Mississippi\EML Warehouse\2022_Entergy_Standard_Equipment_Mississippi_REV.mdb"
        self.SEL_LOCATION = r"C:\Users\mkreege\Documents\DNVGL\Synergi Electric\6\Scripts"
        self.selected_network = None
        self.selected_shns = []
        self.selected_file = None

        self.title("Synergi App")
        self.geometry("400x300")

        self.welcome_label = tk.Label(self, text="Welcome to SHN Analysis App", font=("Helvetica", 16))
        self.welcome_label.pack(pady=20)

        self.select_network_button = tk.Button(self, text="Select Network", command=self.select_network)
        self.select_network_button.pack(pady=10)
        
        self.exit_button = tk.Button(self, text="Exit", command=self.exit_app)
        self.exit_button.pack(pady=10)
        
        self.restart_button = tk.Button(self, text="Restart", command=self.restart_app)
        self.restart_button.pack(pady=10)
        





    def select_network(self):
        file_path = filedialog.askopenfilename(title="Select a .mdb file", filetypes=(("MDB files", "*.mdb"), ("All files", "*.*")))
        if file_path:
            self.selected_file = file_path
            self.select_network_button.destroy()
            self.welcome_label.destroy()

            self.network_var = tk.StringVar()
            self.network_var.set("Select a Network")
            self.network_menu = tk.OptionMenu(self, self.network_var, *network_shns.keys())
            self.network_menu.pack(pady=10)

            self.submit_network_button = tk.Button(self, text="Submit", command=self.submit_network)
            self.submit_network_button.pack(pady=5)
            
    def exit_app(self):
        self.destroy()
        
    def restart_app(self):
        self.destroy()  # Destroy current window
        app = SynergiApp()  # Create new instance of SynergiApp
        app.mainloop()  # Start main loop

    


    def submit_network(self):
        selected_network = self.network_var.get()
        if selected_network == "Select a Network":
            messagebox.showerror("Error", "Please select a network.")
            return

        self.selected_network = selected_network
        self.network_menu.destroy()
        self.submit_network_button.destroy()

        # Now display SHN selection options
        self.shn_vars = []
        self.shn_checkboxes = []

        for shn in network_shns[self.selected_network]:
            var = tk.BooleanVar(value=False)
            self.shn_vars.append(var)
            checkbox = tk.Checkbutton(self, text=shn, variable=var)
            # Pack the checkbox with center alignment and fill option to stretch the checkbox horizontally
            checkbox.pack(anchor="center")
            self.shn_checkboxes.append(checkbox)
    


        self.submit_shns_button = tk.Button(self, text="Submit SHNs", command=self.submit_shns)
        self.submit_shns_button.pack(pady=5)
        
       


        



    def submit_shns(self):
        print("Submitting SHNs...")
        start_time = time.time()

        self.selected_shns = [shn.cget('text') for shn, var in zip(self.shn_checkboxes, self.shn_vars) if var.get()]
        print("Selected SHNs:", self.selected_shns)  # Debugging statement
        if not self.selected_shns:
            print("No SHNs selected")  # Debugging statement
            messagebox.showerror("Error", "Please select at least one SHN.")
            return
    
        for checkbox in self.shn_checkboxes:
            checkbox.destroy()
        self.submit_shns_button.destroy()
        
            # Create a label and entry widget for the growth multiplier
        self.growth_label = tk.Label(self, text="Enter Growth Multiplier:")
        self.growth_label.pack()
        self.growth_entry = tk.Entry(self)
        self.growth_entry.pack()
    
        # Button to confirm growth multiplier and proceed
        self.confirm_button = tk.Button(self, text="Confirm", command=self.confirm_growth_multiplier)
        self.confirm_button.pack(pady=5)

        
        print("SHN submission finished.")
        print("Runtime:", time.time() - start_time, "seconds.")
        
    def confirm_growth_multiplier(self):
        # Get the value entered in the entry widget and update the growth multiplier variable
        growth_multiplier = float(self.growth_entry.get())
        self.growth_multiplier = growth_multiplier
    
        # Destroy widgets related to growth multiplier input
        self.growth_label.destroy()
        self.growth_entry.destroy()
        self.confirm_button.destroy()
    
        # Proceed with processing SHNs
        self.process_shns()


    


    def process_shns(self):
        print("Processing SHNs...")
   

        start_time = time.time()

        if self.selected_network is None or not self.selected_shns:
            messagebox.showerror("Error", "Please select a network and SHNs.")
            return


        
        print("SHN processing finished.")
        print("Runtime:", time.time() - start_time, "seconds.")
        
        switching_operations = {
        "Example Self-Healing Network 1": {
            "No Switching": {"21R0018-1L03": True, "21R0017-1L04": False},
            "R17Open+R18Close": {"21R0018-1L03": False, "21R0017-1L04": True}
        },
        "Example Self-Healing Network 2": {
            "No Switching": {"26R0011-1S04": True,"26R0011-1M02": True, "26R0013-1S04": False,"26R0010-1M02": False},
            "R13Open+R11Close": {"26R0011-1S04": False,"26R0011-1M02": False, "26R0013-1S04": True,"26R0010-1M02": False},
            "R13Close+R10Open": {"26R0011-1S04": True,"26R0011-1M02": True, "26R0013-1S04": False,"26R0010-1M02": True},
            "R10Open+R11Close": {"26R0011-1S04": False,"26R0011-1M02": False, "26R0013-1S04": False,"26R0010-1M02": True},
        },
        "Example Self-Healing Network 3": {
            "No Switching": {"21R0015-1H05":False,"21R0006-1H05":False,"21R0007-1H05":True,"21R0016-1H06":False,"R08174-1H02":True,"R08194-1H02":False,"R08434-1H02":False},
            "R07Close+R06Open": {"21R0015-1H05":False,"21R0006-1H05":True,"21R0007-1H05":False,"21R0016-1H06":False,"R08174-1H02":True,"R08194-1H02":False,"R08434-1H02":False},
            "R07Close+R15Open": {"21R0015-1H05":True,"21R0006-1H05":False,"21R0007-1H05":False,"21R0016-1H06":False,"R08174-1H02":True,"R08194-1H02":False,"R08434-1H02":False},
            "R07Close+R16Open": {"21R0015-1H05":False,"21R0006-1H05":False,"21R0007-1H05":False,"21R0016-1H06":True,"R08174-1H02":True,"R08194-1H02":False,"R08434-1H02":False},
            "R8174Close+R16Open": {"21R0015-1H05":False,"21R0006-1H05":False,"21R0007-1H05":True,"21R0016-1H06":True,"R08174-1H02":False,"R08194-1H02":False,"R08434-1H02":False},
            "R8174Close+R8194Open": {"21R0015-1H05":False,"21R0006-1H05":False,"21R0007-1H05":True,"21R0016-1H06":False,"R08174-1H02":False,"R08194-1H02":True,"R08434-1H02":False},
            "R8174Close+R8434Open": {"21R0015-1H05":False,"21R0006-1H05":False,"21R0007-1H05":True,"21R0016-1H06":False,"R08174-1H02":False,"R08194-1H02":False,"R08434-1H02":True},
        },
        # Add more switching operations as needed
    }


        
        for shn in self.selected_shns:
            print(f"Processing SHN: {shn}")
            self.process_reclosers(self.selected_file, [shn], switching_operations)

        
   
    
    def process_reclosers(self,selected_file, selected_shns, switching_operations):

        print("Processing reclosers...")
 
    
        try:
            print("Initializing COM library...")
            pythoncom.CoInitialize()
    
            # Create the Solver
            s = Dispatch("SESolver.StonerElectricSolver")
            s.Init("", "kilowatt")
    
            # Clear and connect the Solver model
            s.Model().Clear()
            s.Model().Connect()
    
            # Load feeders
            m = s.Settings().DataSources().Add("2023 Southaven Network 1.024",
                                               SELib.SECDSProvider.seDSPAccessPersonal,
                                               SELib.SECDSContents.seDSCModel,
                                               selected_file,
                                               "",
                                               "",
                                               "")
           

            
            
            
            recloser_names = [recloser_name for shn in selected_shns for operation in switching_operations.get(shn, {}).values() for recloser_name in operation.keys()]
            feeder_name_set = set()
            for recloser_name in recloser_names:
               feeder_name = recloser_name[-4:]  # Get the last 4 characters of the recloser name
               feeder_name_set.add(feeder_name)
            
            for feeder_name in feeder_name_set:
                s.Model().SetFeederToBeLoaded(feeder_name)


            # Get reclosers for the selected network and SHNs
    
            s.Model().LoadFromDataSource(m)
            s.Model().Connect()  # Load equipment
            w = s.Settings().DataSources().Add("2022_Entergy_Standard_Equipment_Mississippi_REV",
                                               SELib.SECDSProvider.seDSPAccessPersonal,
                                               SELib.SECDSContents.seDSCEquipment,
                                               self.warehouse_file,
                                               "",
                                               "",
                                               "")
            s.Warehouse().LoadFromDataSource(w)
            numLoads = s.Model().Loads().Count()
            print("Number of loads in model is: ", str(numLoads))
            
            self.growthmultiplier = self.growth_multiplier
            totalLoad = 0
            
            for i in range(numLoads):
                load = s.Model().Loads().Item(i)
                
                # Calculate total load for all load types
                thisloadA = load.cxPQLoad(SELib.SEPhase.seA).dReal
                thisloadB = load.cxPQLoad(SELib.SEPhase.seB).dReal
                thisloadC = load.cxPQLoad(SELib.SEPhase.seC).dReal
                totalLoad += thisloadA + thisloadB + thisloadC
                
                # Apply growth multiplier only to load type 2
                if load.eLoadType() == 2:
                    newloadA = self.growthmultiplier * thisloadA
                    newloadB = self.growthmultiplier * thisloadB
                    newloadC = self.growthmultiplier * thisloadC
                    load.cxPQLoad(SELib.SEPhase.seA).dReal = newloadA
                    load.cxPQLoad(SELib.SEPhase.seB).dReal = newloadB
                    load.cxPQLoad(SELib.SEPhase.seC).dReal = newloadC
            
            print("Total load for all load types is:", totalLoad)

            
            results_dict = {}
            
            for shn in selected_shns:
                
                # Access the switching operations for the current SHN
                switching_operation = switching_operations.get(shn)
                
                if switching_operation:
                   

                    # Loop through each operation for the current SHN
                    for operation_name, recloser_states in switching_operation.items():
                        
                        # Print the processing operation
                        print(f"Processing operation: {operation_name}")
                        recloser_info_list = []  # Moved here to accumulate info for all reclosers in the operation
                        # Loop through each recloser and its state for the current operation
                        for recloser_name, state in recloser_states.items():
                            # Print the setting of recloser state
                            print(f"Setting recloser: {recloser_name} to state: {state}")
                            # Set the recloser state accordingly
                            recloser = s.Model().Reclosers().Item(recloser_name)
                            if recloser:
                                recloser.bIsOpen = state
                                print(f"Recloser {recloser_name} state set to {state}")
                            else:
                                print(f"Recloser {recloser_name} not found in model.")
                        # Perform a load flow analysis after setting all reclosers in the operation
                        print("Running load flow analysis...")
                       
                        
                        load_flow = s.Engine()
                        load_flow.Run2(SELib.SEAppTypes.seLoadFlow)
                        
                        # Get recloser info for all reclosers in the operation
                        for recloser_name, state in recloser_states.items():
                            recloser = s.Model().Reclosers().Item(recloser_name)
                            if recloser:
                                recloser_info = self.get_recloser_info(recloser)
                                recloser_info_list.append(recloser_info)
                        
                        results_dict[operation_name] = recloser_info_list  # Store info for all reclosers in the operation
                        shn_link = link_to_shns.get(shn, [""])
                        shn_pic = {"Link to SHN Picture" : shn_link[0]}
                        results_dict[operation_name].append(shn_pic)

                        
                        num_of_sections = s.Model().Sections().count()
                        for num in range(num_of_sections):
                            section = s.Model().Sections().Item(num)
                            section_name = section.sName
                            available_phases = self.get_available_phases(section_name)
                            # Check for voltage and loading conditions for each available phase
                            for phase in available_phases:
                                if phase == SELib.SEResultsPhase.seRpA:
                                    volts = section.Results().dVoltsOut(phase)
                                    emer_loading = section.Results().dPctEmerLoading(phase)
                                elif phase == SELib.SEResultsPhase.seRpB:
                                    volts = section.Results().dVoltsOut(phase)
                                    emer_loading = section.Results().dPctEmerLoading(phase)
                                elif phase == SELib.SEResultsPhase.seRpC:
                                    volts = section.Results().dVoltsOut(phase)
                                    emer_loading = section.Results().dPctEmerLoading(phase)
                                
                                # Check voltage and loading conditions
                                if (0< volts <= 112) or (0< emer_loading > 100):
                                    
                                    section_info = self.get_section_info(section,available_phases)
                                    
                                    results_dict[operation_name].append(section_info)
                                    
        
                else:
                    print(f"No switching operations defined for SHN: {shn}")
            
            self.write_recloser_info_to_excel(results_dict, selected_shns)
        
        except Exception as e:
            print("Error when processing reclosers:", e)
        finally:
            print("Uninitializing COM library")
            pythoncom.CoUninitialize()
            
    
    def get_available_phases(self, section_name):
        phases = set()
        if "A" in section_name:
            phases.add(SELib.SEResultsPhase.seRpA)
        if "B" in section_name:
            phases.add(SELib.SEResultsPhase.seRpB)
        if "C" in section_name:
            phases.add(SELib.SEResultsPhase.seRpC)
        return phases
 
            
    def get_recloser_info(self, recloser):
        return {
            "Recloser Name": recloser.sName,
            "Recloser Status": "open" if recloser.bIsOpen else "closed",
            "Recloser Distance": float(recloser.Results().dDistFromSourceMUL()),
            "Recloser Amps A": int(recloser.Results().dAmpsInto(SELib.SEResultsPhase.seRpA)),
            "Recloser Amps B": int(recloser.Results().dAmpsInto(SELib.SEResultsPhase.seRpB)),
            "Recloser Amps C": int(recloser.Results().dAmpsInto(SELib.SEResultsPhase.seRpC)),
            "Recloser Line Pickup Amps": int(recloser.PhaseUnit().dPickupAmps),
            "Recloser Ground Pickup Amps": int(recloser.GroundUnit().dPickupAmps),
            "Recloser Customer Count": int((recloser.Results().dConnCustInto(SELib.SEResultsPhase.seRpB)) + (recloser.Results().dConnCustInto(SELib.SEResultsPhase.seRpA)) + (recloser.Results().dConnCustInto(SELib.SEResultsPhase.seRpC))),
            "Recloser KVA Total": int((recloser.Results().dConnKvaInto(SELib.SEResultsPhase.seRpB)) + (recloser.Results().dConnKvaInto(SELib.SEResultsPhase.seRpA)) + (recloser.Results().dConnKvaInto(SELib.SEResultsPhase.seRpC))),        
            "Recloser Volts A": int(recloser.Results().dVoltsOut(SELib.SEResultsPhase.seRpA)),
            "Recloser Volts B": int(recloser.Results().dVoltsOut(SELib.SEResultsPhase.seRpB)),
            "Recloser Volts C": int(recloser.Results().dVoltsOut(SELib.SEResultsPhase.seRpC)),
            "Recloser Pct Loading A": int(recloser.Results().dPctLoading(SELib.SEResultsPhase.seRpA)),
            "Recloser Pct Loading B": int(recloser.Results().dPctLoading(SELib.SEResultsPhase.seRpB)),
            "Recloser Pct Loading C": int(recloser.Results().dPctLoading(SELib.SEResultsPhase.seRpC)),

        }


        
    def get_section_info(self,section, available_phases):
        
        info = {
        "Line Name": section.sName,
        "Line Distance": float(section.Results().dDistFromSourceMUL()),
        "Feeder Name": None
        }
        try:
            feeder = section.Feeder()
            if feeder:
                info["Feeder Name"] = feeder.sName
            else:
                info["Feeder Name"] = "Unknown Feeder"
        except Exception as e:
            # If an error occurs, you can choose to set a default value or log the error
            print(f"Error retrieving feeder name for section {section.sName}: {e}")
            info["Feeder Name"] = "Error retrieving feeder"

    
        # Add phase-specific data based on the available phases
       
        for phase in available_phases:
            phase_name = ""
            if phase == SELib.SEResultsPhase.seRpA:
                phase_name = "A"
            elif phase == SELib.SEResultsPhase.seRpB:
                phase_name = "B"
            elif phase == SELib.SEResultsPhase.seRpC:
                phase_name = "C"
   
    
            info[f"Line Size {phase_name}"] = section.sPhaseConductor(phase)
            info[f"Line Amps {phase_name}"] = int(section.Results().dAmpsInto(phase))
            info[f"Line Volts {phase_name}"] = int(section.Results().dVoltsOut(phase))
            info[f"Line Emer Pct Loading {phase_name}"] = int(section.Results().dPctEmerLoading(phase))
            info[f"Line Customer Count {phase_name}"] = int(section.Results().dConnCustInto(phase))
            info[f"Line KVA Total {phase_name}"] = int(section.Results().dConnKvaInto(phase))
            
        # Calculate imbalance percentage based on available phases (if needed)
        # Add additional calculations here
    
        return info
    
    def write_recloser_info_to_excel(self, results_dict, selected_shns):
        print("Writing recloser info to Excel...")
        start_time = time.time()
    
        try:
            print("Working on Excel")
            # Create Excel writer
            output_results_file = os.path.join(os.path.dirname(self.selected_file), f"{os.path.splitext(os.path.basename(self.selected_file))[0]}_{'_'.join(selected_shns)}_results{(self.growthmultiplier)}.xlsx")
    
            with pd.ExcelWriter(output_results_file, engine='xlsxwriter') as writer:
                for operation_name, results in results_dict.items():
                    df = pd.DataFrame(results)
                    # Write each operation results to a separate sheet
                    df.to_excel(writer, index=False, sheet_name=operation_name)
    
            wb = load_workbook(output_results_file)
    
            for operation_name in wb.sheetnames:  # Iterate through each sheet name
                ws = wb[operation_name]
                ws.auto_filter.ref = ws.dimensions
    
                # Define the fill colors
                highlight_fill_red = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    
                # Loop to look at columns T, Z, and AF (columns 20, 26, and 32 in Excel)
                # Python indices: columns T=20 (index 19), Z=26 (index 25), AF=32 (index 31)
                columns_to_check_1 = [23, 29, 35]
                for col in columns_to_check_1:
                    for row in ws.iter_cols(min_row=2, max_row=ws.max_row, min_col=col, max_col=col):
                        for cell in row:
                            if cell.value is not None and cell.value <= 112:
                                # Apply red fill if value <= 112
                                cell.fill = highlight_fill_red
    
                # Loop to look at columns U, AA, and AG (columns 21, 27, and 33 in Excel)
                # Python indices: columns U=21 (index 20), AA=27 (index 26), AG=33 (index 32)
                columns_to_check_2 = [24, 30, 36]
                for col in columns_to_check_2:
                    for row in ws.iter_cols(min_row=2, max_row=ws.max_row, min_col=col, max_col=col):
                        for cell in row:
                            if cell.value is not None and cell.value >= 100:
                                # Apply red fill if value >= 100
                                cell.fill = highlight_fill_red
    

                empty_row = 1
                while ws.cell(row=empty_row, column=1).value is not None:
                    empty_row += 1
                
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=4, max_col=8):
                    c_value, d_value, e_value, f_value, h_value = row
                    
                    if c_value.value is not None and d_value.value is not None and e_value.value is not None and f_value.value is not None:
                        if c_value.value > 0 and d_value.value > 0 and e_value.value > 0 and f_value.value > 0:
                            if c_value.value > f_value.value or d_value.value > f_value.value or e_value.value > f_value.value:
                                f_value.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                                ws.cell(row=empty_row, column=1, value="Switching Operation will not occur based on pickup amps")
                                ws.cell(row=empty_row, column=1).fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                                empty_row += 1
                
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=4, max_col=8, values_only=True):
                    d_val, e_val, f_val, g_val, h_val = row
                    d_val = d_val if d_val is not None else 0
                    e_val = e_val if e_val is not None else 0
                    f_val = f_val if f_val is not None else 0
                    h_val = h_val if h_val is not None else 0
                    max_diff = max(d_val, e_val, f_val) - min(d_val, e_val, f_val)
                    if max_diff > h_val:
                        h_value = h_val
                        if h_value is not None and h_value > 0:
                            h_cell = ws.cell(row=row[0], column=8)
                            h_cell.fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                            ws.cell(row=empty_row, column=1, value="Switching Operation won't occur due to ground pickup amps")
                            ws.cell(row=empty_row, column=1).fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                            empty_row += 1
                
                for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=4, max_col=8):
                    _, _, _, f_value, h_value = row
                    
                    if f_value.value is not None and (f_value.value == 0 or f_value.value >= 800):
                        f_value.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")  # Highlight 
                        ws.cell(row=empty_row, column=1, value="Inaccurate Settings")
                        ws.cell(row=empty_row, column=1).fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                        empty_row += 1
                
                    if h_value.value is not None and (h_value.value == 0 or h_value.value >= 800):
                        h_value.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")  # Highlight yellow
                        ws.cell(row=empty_row, column=1, value="Inaccurate Settings")
                        ws.cell(row=empty_row, column=1).fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                        empty_row += 1


                            
                 
            # Save the modified Excel file
            wb.save(output_results_file)

            print("Excel file created successfully")
            # Open the Excel file
            os.startfile(output_results_file)
    
        except Exception as e:
            print("Error when writing recloser info to Excel:", e)
        print("Runtime:", time.time() - start_time, "seconds.")



    
    

if __name__ == "__main__":
    # Define your network_shns dictionary here 
    # Dictionary to store SHNs for each network 
    network_shns = {"Example Network 1": ["Example Self-Healing Network 1","Example Self-Healing Network 2","Example Self-Healing Network 3"],
                    }
    link_to_shns = {'Example Self-Healing Network 1': ["Example link to site documenting shn"],
                    'Example Self-Healing Network 2': ["Example link to site documenting shn"],
                    'Example Self-Healing Network 3': ["Example link to site documenting shn"],
                    }
    app = SynergiApp() 
    app.mainloop()
        #With these fixes, the program should properly check if a network and SHNs are selected before proceeding with the processing. If both are selected, it will process the reclosers accordingly.
