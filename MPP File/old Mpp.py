from datetime import datetime
from projectlib import Project, Task

# Create a new project
project = Project("DST Beachhead Implementation")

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

# Define tasks and subtasks
tasks = [
    Task("Initiation Phase", start_date=datetime(2024, 1, 1), end_date=datetime(2024, 1, 15), subtasks=[
        Task("Project Kickoff Meeting", start_date=datetime(2024, 1, 1), end_date=datetime(2024, 1, 3), subtasks=[
            Task("Schedule kickoff meeting", roles["Project Manager"]),
            Task("Conduct kickoff meeting", roles["Project Manager"])
        ]),
        Task("Stakeholder Identification", start_date=datetime(2024, 1, 4), end_date=datetime(2024, 1, 6), subtasks=[
            Task("Identify stakeholders", roles["Project Manager"]),
            Task("Document stakeholders", roles["Project Manager"])
        ]),
        Task("Approval and Sign-off", start_date=datetime(2024, 1, 7), end_date=datetime(2024, 1, 15), subtasks=[
            Task("Obtain approvals from Infrastructure Architecture", roles["Infrastructure Architect"]),
            Task("Obtain approvals from Data Architecture", roles["Data Architect"]),
            Task("Obtain approvals from Product Engineering Build & Architecture", roles["Product Engineer"]),
            Task("Obtain approvals from Solution Architecture", roles["Solution Architect"]),
            Task("Obtain approvals from Cyber Architecture", roles["Cyber Architect"]),
            Task("Obtain approvals from Digital Transformation", roles["Digital Transformation Lead"])
        ])
    ]),
    Task("Planning Phase", start_date=datetime(2024, 1, 16), end_date=datetime(2024, 2, 15), subtasks=[
        Task("Define Project Scope", start_date=datetime(2024, 1, 16), end_date=datetime(2024, 1, 22), subtasks=[
            Task("Document scope of Beachhead solution", roles["Project Manager"]),
            Task("Identify in-scope items", roles["Project Manager"]),
            Task("Identify out-of-scope items", roles["Project Manager"])
        ]),
        Task("Develop Project Plan", start_date=datetime(2024, 1, 23), end_date=datetime(2024, 2, 5), subtasks=[
            Task("Create detailed project plan", roles["Project Manager"]),
            Task("Define timelines", roles["Project Manager"]),
            Task("Allocate resources", roles["Project Manager"]),
            Task("Set milestones", roles["Project Manager"])
        ]),
        Task("Risk Management Plan", start_date=datetime(2024, 2, 6), end_date=datetime(2024, 2, 15), subtasks=[
            Task("Identify potential risks", roles["Project Manager"]),
            Task("Develop mitigation strategies", roles["Project Manager"])
        ])
    ]),
    # Add other phases similarly...
]

# Add tasks to the project
for task in tasks:
    project.add_task(task)

# Save the project to an MPP file
project.save('DST_Beachhead_Implementation.mpp')

print("The MPP file has been created successfully.")
