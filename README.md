# dorm-scavenger-hunt

# Dorm Scavenger Hunt

A web app for running a photo scavenger hunt, built for my dorm's
Queen Week at Notre Dame with 256 undergraduates on 6 teams.

## Features
- Players submit photos under a category and team
- Points are calculated automatically for each photo
- Commissioners can review, approve, reject and edit entries
- Possible duplicate entries are flagged
- Team standings are visible only to admins and refresh every 30 seconds
- Event settings, teams and categories are editable in Google Sheets

## Built with
- Google Apps Script
- HTML, CSS and JavaScript
- Google Sheets (data) and Google Drive (photos)

## Setup
1. Create a Google Sheet and open Extensions > Apps Script.
2. Add the .gs and .html files from this repository.
3. Run the `setup` function once and approve the permissions.
4. Choose Deploy > New deployment > Web app.
