#!/usr/bin/env python3
"""
Create a sample Excel file for testing the SharePoint List import
"""

import pandas as pd
from datetime import datetime, timedelta
import random

def create_sample_excel(filename='sample_data.xlsx'):
    """Create a sample Excel file with example data"""

    # Sample data for a typical form/survey scenario
    data = {
        'Title': [
            'John Smith',
            'Jane Doe',
            'Bob Johnson',
            'Alice Williams',
            'Charlie Brown',
            'Diana Prince',
            'Edward Norton',
            'Fiona Apple',
            'George Martin',
            'Helen Troy'
        ],
        'Email': [
            'john.smith@example.com',
            'jane.doe@example.com',
            'bob.johnson@example.com',
            'alice.williams@example.com',
            'charlie.brown@example.com',
            'diana.prince@example.com',
            'edward.norton@example.com',
            'fiona.apple@example.com',
            'george.martin@example.com',
            'helen.troy@example.com'
        ],
        'Department': [
            'Sales',
            'Marketing',
            'IT',
            'HR',
            'Finance',
            'Sales',
            'IT',
            'Marketing',
            'Finance',
            'HR'
        ],
        'StartDate': [
            (datetime.now() - timedelta(days=random.randint(30, 1000))).date()
            for _ in range(10)
        ],
        'PhoneNumber': [
            f'+1-555-{random.randint(100, 999)}-{random.randint(1000, 9999)}'
            for _ in range(10)
        ],
        'Status': [
            random.choice(['Active', 'On Leave', 'Active', 'Active'])
            for _ in range(10)
        ],
        'Score': [
            random.randint(60, 100)
            for _ in range(10)
        ],
        'Comments': [
            'Sample comment ' + str(i)
            for i in range(1, 11)
        ]
    }

    # Create DataFrame
    df = pd.DataFrame(data)

    # Create Excel writer object
    with pd.ExcelWriter(filename, engine='openpyxl') as writer:
        # Write main data sheet
        df.to_excel(writer, sheet_name='EmployeeData', index=False)

        # Create a second sheet with different data (survey responses example)
        survey_data = {
            'ResponseID': [f'RESP-{1000+i}' for i in range(1, 11)],
            'Timestamp': [
                datetime.now() - timedelta(hours=random.randint(1, 72))
                for _ in range(10)
            ],
            'Question1': [random.choice(['Yes', 'No', 'Maybe']) for _ in range(10)],
            'Question2': [random.randint(1, 5) for _ in range(10)],
            'Question3': [random.choice(['Option A', 'Option B', 'Option C']) for _ in range(10)],
            'FeedbackComments': [f'This is feedback comment {i}' for i in range(1, 11)]
        }

        df_survey = pd.DataFrame(survey_data)
        df_survey.to_excel(writer, sheet_name='SurveyResponses', index=False)

    print(f'✓ Sample Excel file created: {filename}')
    print(f'  - Sheet 1: EmployeeData ({len(df)} rows)')
    print(f'  - Sheet 2: SurveyResponses ({len(df_survey)} rows)')
    print(f'\nColumns in EmployeeData sheet:')
    for col in df.columns:
        print(f'  - {col}')
    print(f'\nYou can use this file to test the import scripts.')

if __name__ == '__main__':
    create_sample_excel()
