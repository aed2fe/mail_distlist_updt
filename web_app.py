#!/usr/bin/env python3
"""
Flask web application for managing kindergarten distribution lists.
"""

from flask import Flask, request, jsonify, render_template, send_from_directory
from werkzeug.utils import secure_filename
import os
from openpyxl import load_workbook
from office365_api import Office365DistributionList
from collections import defaultdict

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = 'uploads'
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max file size
app.config['ALLOWED_EXTENSIONS'] = {'xlsx', 'xls'}

# Distribution list names
DISTRIBUTION_LISTS = ['Frösche', 'Maulwürfe', 'Sternschnuppen', 'Regenbögen']

# Ensure upload folder exists
os.makedirs(app.config['UPLOAD_FOLDER'], exist_ok=True)


def allowed_file(filename):
    """Check if file extension is allowed."""
    return '.' in filename and \
           filename.rsplit('.', 1)[1].lower() in app.config['ALLOWED_EXTENSIONS']


def extract_emails_from_excel(filepath):
    """Extract emails grouped by kindergarten group from Excel file."""
    workbook = load_workbook(filepath, data_only=True)
    sheet = workbook.active

    grouped_emails = defaultdict(list)

    for row_idx, row in enumerate(sheet.iter_rows(min_row=2, values_only=True), start=2):
        kindergarten_group = row[0] if len(row) > 0 else None
        email1 = row[23] if len(row) > 23 else None
        email2 = row[24] if len(row) > 24 else None

        if not kindergarten_group:
            continue

        group = str(kindergarten_group).strip()

        if email1 and str(email1).strip():
            grouped_emails[group].append(str(email1).strip().lower())

        if email2 and str(email2).strip():
            grouped_emails[group].append(str(email2).strip().lower())

    return dict(grouped_emails)


def get_o365_client():
    """Get authenticated Office 365 client."""
    o365 = Office365DistributionList()
    if not o365.authenticate():
        raise Exception("Office 365 authentication failed")
    return o365


def compare_lists(current_members, desired_members):
    """Compare two lists and return additions and removals."""
    current_set = set(current_members)
    desired_set = set(desired_members)

    to_add = sorted(desired_set - current_set)
    to_remove = sorted(current_set - desired_set)

    return {
        'to_add': to_add,
        'to_remove': to_remove,
        'unchanged': len(current_set & desired_set)
    }


@app.route('/')
def index():
    """Serve the main page."""
    return render_template('index.html', distlists=DISTRIBUTION_LISTS)


@app.route('/api/analyze', methods=['POST'])
def analyze_excel():
    """Analyze uploaded Excel file and return proposed changes."""
    if 'file' not in request.files:
        return jsonify({'error': 'No file provided'}), 400

    file = request.files['file']

    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400

    if not allowed_file(file.filename):
        return jsonify({'error': 'Invalid file type. Only .xlsx and .xls allowed'}), 400

    try:
        # Save uploaded file
        filename = secure_filename(file.filename)
        filepath = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(filepath)

        # Extract emails from Excel
        excel_emails = extract_emails_from_excel(filepath)

        # Connect to Office 365
        o365 = get_o365_client()

        results = {}

        # Process each distribution list
        for distlist_name in DISTRIBUTION_LISTS:
            # Find the distribution list
            dist_list = o365.find_distribution_list(distlist_name)

            if not dist_list:
                results[distlist_name] = {
                    'error': f'Distribution list not found',
                    'found': False
                }
                continue

            # Get current members
            current_members = o365.get_distribution_list_members(dist_list['id'])

            # Get desired members from Excel
            desired_members = excel_emails.get(distlist_name, [])

            # Compare
            comparison = compare_lists(current_members, desired_members)

            results[distlist_name] = {
                'found': True,
                'current_count': len(current_members),
                'desired_count': len(desired_members),
                'to_add': comparison['to_add'],
                'to_remove': comparison['to_remove'],
                'unchanged': comparison['unchanged']
            }

        # Clean up uploaded file
        os.remove(filepath)

        return jsonify(results)

    except Exception as e:
        return jsonify({'error': str(e)}), 500


@app.route('/api/check-member', methods=['POST'])
def check_member():
    """Check if an email address is in a distribution list."""
    data = request.json

    if not data or 'distlist' not in data or 'email' not in data:
        return jsonify({'error': 'Missing distlist or email parameter'}), 400

    distlist_name = data['distlist']
    email = data['email'].strip().lower()

    if distlist_name not in DISTRIBUTION_LISTS:
        return jsonify({'error': 'Invalid distribution list'}), 400

    try:
        # Connect to Office 365
        o365 = get_o365_client()

        # Find the distribution list
        dist_list = o365.find_distribution_list(distlist_name)

        if not dist_list:
            return jsonify({'error': f'Distribution list "{distlist_name}" not found'}), 404

        # Get current members
        current_members = o365.get_distribution_list_members(dist_list['id'])

        # Check if email is in the list
        is_member = email in current_members

        return jsonify({
            'distlist': distlist_name,
            'email': email,
            'is_member': is_member,
            'total_members': len(current_members)
        })

    except Exception as e:
        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
