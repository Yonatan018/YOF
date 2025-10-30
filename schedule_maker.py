import pandas as pd
import numpy as np
from datetime import datetime, date
from collections import deque
from openpyxl.styles import PatternFill, Font
from openpyxl import Workbook
import os 

SHIFT_CAP_SOUND = 3


# import re
# def clean_string(value):
#     # Remove any characters that are not allowed in Excel
#     return re.sub(r'[\x00-\x1F\x7F]', '', str(value))

class Person:
    def __init__(self, first_name:str, last_name:str , availability: list, leader:bool):
        # self.team= list()
        self.id = id(self)
        self.first_name = first_name
        self.last_name = last_name
        self.available_dates =  availability
        self.leader=leader
        self.num_shifts=0

class Team:
    def __init__(self, name: str, members_list:list, schedule: dict, shift_capacity:int):
        self.name = name
        self.team= members_list
        self.schedule = schedule
        self.shift_capacity = shift_capacity

# Create a dictionary to hold the availability of each person
# The keys will be the dates, and the values will be lists of names
dir_path = os.path.dirname(os.path.realpath(__file__))
month= input('Enter the month to schedule: ')
file_path = f'Beschikbaarheid {month} (Responses).xlsx'
df = pd.read_excel(file_path, engine='openpyxl')

Schedule = {}
list_of_members =[]
leader_stack = deque()
priority_stack = deque()

# Iterate through the rows of the DataFrame to create Person instances
for _, row in df.iterrows():
    first_name = row['Voornaam']
    last_name = row['Achternaam']
    
    if(row['Beschikbare Dagen']):
        row['Datum Beschikbaar'] = row['Beschikbare Dagen']
        
    # Check if 'Datum Beschikbaar' is NaN before splitting
    if pd.isna(row['Datum Beschikbaar']):
        print(f"Skipping {first_name} {last_name}: No available dates provided.\n")
        continue  # Skip this person

    try:
        available_dates = [datetime.strptime(d.strip(), "%d-%m-%Y").date() 
                           for d in str(row['Datum Beschikbaar']).split(',')]
    except Exception as e:
        print(f"Error parsing dates for {first_name} {last_name}: {e}")
        continue  # Skip if there's a parsing issue

    for d in available_dates:
        if d not in Schedule:
            Schedule[d] = []

    leader = bool(row['Leider'])
    person = Person(first_name, last_name, available_dates, leader)
    list_of_members.append(person)
    print(f"Added {first_name} {last_name} to the {'leader' if leader else 'priority'} stack.\n\t available dates: {available_dates}")

list_of_members.sort(key=lambda x: len(x.available_dates))  # ✅ Correct

Sound_Team = Team('Sound Team', list_of_members, Schedule, SHIFT_CAP_SOUND)
print(f"Sound Team has {len(Sound_Team.team)} members.\n")
for t in Sound_Team.team:
    print(f"{t.first_name}, {len(t.available_dates)} available dates, leader: {t.leader}")
    if t.leader:
        leader_stack.append(t)
    else:
        priority_stack.append(t)

print(f"\nLeader stack: {[p.first_name for p in leader_stack]}")
print(f"Priority stack: {[p.first_name for p in priority_stack]}")

for p in leader_stack:
    for d in p.available_dates:
        Sound_Team.schedule[d].append(p)
        p.num_shifts += 1
        
for p in priority_stack:
    for d in p.available_dates:
        Sound_Team.schedule[d].append(p)
        p.num_shifts += 1


assigned_primary = set() 

# print schedule
for date, team in Sound_Team.schedule.items():
    team.sort(key=lambda x: x.num_shifts)  # Sort by shifts, but we'll adjust placements
    
    primary_team = []  # The top 3 people for the day
    backup_team = []   # The rest

    for person in team:
        if len(primary_team) < 3:
            if person not in assigned_primary:
                assigned_primary.add(person)  # Mark as assigned in top 3
                primary_team.append(person)
            else:
                backup_team.append(person)
        else:
            backup_team.append(person)

    # Fill remaining spots in primary team if it's not full
    while len(primary_team) < 3 and backup_team:
        primary_team.append(backup_team.pop(0))

    # Update the schedule
    Sound_Team.schedule[date] = primary_team + backup_team

# print the adjusted schedule
for date, team in Sound_Team.schedule.items():
    print(f"\n{date}: Primary Team (Top 3) - {[(p.first_name, p.num_shifts) for p in team[:3]]}, Backups - {[(p.first_name, p.num_shifts) for p in team[3:]]}")

#df excel file
output_file = f'Sound_Team_Rooster_{month}.xlsx'

# Convert schedule dictionary into a structured list
schedule_data = []
max_cols = max(len(people) for people in Sound_Team.schedule.values()) + 1
for d, team in sorted(Sound_Team.schedule.items()):  # Sort dates
    primary_team = team[:3]  # First 3 assigned members (Green)
    backup_team = team[3:]  # The rest (Yellow)

    # Extract names
    primary_names = [f"{p.first_name} {p.last_name[0].upper()}" for p in primary_team]
    backup_names = [f"{p.first_name} {p.last_name[0].upper()}" for p in backup_team]

    # Ensure primary_names has exactly 3 elements
    while len(primary_names) < 3:
        primary_names.append("")  # Fill empty slots

    # Ensure backup_names is at least one empty space if no backups
    if not backup_names:
        backup_names.append("")

  
    row = [d.strftime("%d")] + primary_names + backup_names
    schedule_data.append(row)
    headers = [f"{month}", "Ingedeeld", "Ingedeeld", "Ingedeeld"]

# Correct headers (8 columns)
for i in range(1, max_cols-3):
    headers.append(f"Mogenlijk")

# Convert to DataFrame
df = pd.DataFrame(schedule_data, columns=headers)

# Create an Excel file
wb = Workbook()
ws = wb.active
ws.title = f"Rooster {month}"

# Add headers with styling
gray_fill = PatternFill(fill_type="solid", start_color="D3D3D3")  # Light gray for headers
bold_font = Font(bold=True)
for col_idx, header in enumerate(headers, start=1):
    cell = ws.cell(row=1, column=col_idx, value=header)
    cell.font = bold_font
    cell.fill = gray_fill

# Define cell styles
green_fill = PatternFill(fill_type="solid", start_color="A2D296")  # Green for primary team
yellow_fill = PatternFill(fill_type="solid", start_color="E4F670")  # Yellow for backup team

# Write schedule data
row_idx = 2
for row in schedule_data:
    for col_idx, value in enumerate(row, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=value)

        # Apply green fill to primary team (columns 2-4)
        if 2 <= col_idx <= 4 and value:
            cell.fill = green_fill

        # Apply yellow fill to backup team (columns 7-8)
        if col_idx >= 5 and value:
            cell.fill = yellow_fill

    row_idx += 1

# Save the Excel file
wb.save(output_file)
print(f"Excel file '{output_file}' exported successfully!")