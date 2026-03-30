import win32com.client
from datetime import datetime

# Roles dictionary for assigning resources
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


def create_mpp_task(ms_project, name, start_date, end_date, assigned_to=None):
    """
    Creates a task in Microsoft Project with the given details.

    Args:
        ms_project (win32com.client.Dispatch): Instance of the Microsoft Project application.
        name (str): Name of the task.
        start_date (datetime): Start date of the task.
        end_date (datetime): End date of the task.
        assigned_to (str, optional): Resource to assign the task to (using role abbreviation from roles dictionary). Defaults to None.
    """
    task = ms_project.Tasks.Add(name)
    task.Start = start_date.strftime("%m/%d/%Y")  # Format date for MS Project
    task.Finish = end_date.strftime("%m/%d/%Y")
    if assigned_to:
        task.AssignedTo = roles[assigned_to]  # Assign task based on role abbreviation
    return task


def create_mpp_file(filename, project_name, tasks):
    """
    Creates a new Microsoft Project file with the given details.

    Args:
        filename (str): Name of the MPP file to save.
        project_name (str): Name of the project.
        tasks (list[Task]): List of tasks with details (name, start date, end date, assigned role).
    """
    # Create Microsoft Project application instance (make sure it's visible for debugging)
    app = win32com.client.Dispatch("MSProject.Application")
    app.Visible = False  # Set to False to hide the application window

    try:
        # Create a new project and store the returned object
        new_project = app.FileNew()
        new_project.Name = project_name

        # ... rest of your code ...

    except Exception as e:
        print(f"Error creating MPP file: {str(e)}")
        return False

    # ... rest of your code ...

    return True