import win32com.client as win32
import pandas as pd

# Load the project plan from the Excel file
df = pd.read_excel("C:\\Script\\rmg\\MPP File\\DST_Beachhead_Implementation_Plan_with_Subtasks.xlsx")

# Convert tz-naive timestamps to localized timestamps
df['Start Date'] = pd.to_datetime(df['Start Date']).dt.tz_localize('UTC')
df['End Date'] = pd.to_datetime(df['End Date']).dt.tz_localize('UTC')

# Define roles
roles = {
    "Project Manager": "PM",
    "Infrastructure Architect": "IA",
    "Data Architect": "DA",
    "Product Engineer": "PE",
    "Solution Architect": "SA",
    "Cyber Architect": "CA",
    "Digital Transformation Lead": "DTL",
    "Atos Team": "AT",
    "Capgemini Team": "CT",
    "BT Team": "BT"
}

# Create a new MS Project application instance
ms_project = win32.Dispatch("MSProject.Application")
ms_project.Visible = True

# Add a new project
project = ms_project.Projects.Add()

# Iterate over the rows in the DataFrame and add tasks to the project
for index, row in df.iterrows():
    phase = row['Phase']
    task_name = row['Task']
    subtask_name = row['Subtask']
    role = row['Role']
    start_date = row['Start Date']
    end_date = row['End Date']
    
    # Add phase as a summary task if it doesn't already exist
    if not any(task.Name == phase for task in project.Tasks):
        phase_task = project.Tasks.Add(phase)
        phase_task.OutlineLevel = 1
        phase_task.Manual = False  # Set Task Mode to Automatic
    
    # Find the phase task
    phase_task = next(task for task in project.Tasks if task.Name == phase)
    
    # Add task or subtask under the phase
    if task_name:
        task = project.Tasks.Add(task_name)
        task.OutlineLevel = 2
        task.Start = start_date
        task.Finish = end_date
        task.ResourceNames = roles.get(role, role)  # Assign role to ResourceNames
        task.Manual = False  # Set Task Mode to Automatic
    if subtask_name:
        subtask = project.Tasks.Add(subtask_name)
        subtask.OutlineLevel = 3
        subtask.Start = start_date
        subtask.Finish = end_date
        subtask.ResourceNames = roles.get(role, role)  # Assign role to ResourceNames
        subtask.Manual = False  # Set Task Mode to Automatic

print("The MPP file has been created successfully.")
