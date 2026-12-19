# My Movie Shelf

A Python-based application for managing a physical movie
collection and helping users select movies based on their
preferences.

## Project Overview

This project transforms inconsistently structured Excel data
into a relational SQLite database that supports movie
collection management and selection.

## Features

- Movie collection search and filtering
- Watch status tracking
- Movie selection based on runtime, release year and ratings
- Random movie selection
- OMDb API integration
- Collection data visualization

## Technologies

- Python
- SQLite
- SQL
- openpyxl
- Matplotlib
- OMDb API

## Data Pipeline

1. Extract original Excel data.
2. Clean, standardize and reconcile source records.
3. Generate structured JSON files.
4. Load transformed records into a SQLite database.
5. Query and update the database through the application.

## Data Privacy

Original source data and the generated database are excluded
from this repository. Running this version requires the
original project data and database setup.

## Version

1.0.0 - Initial academic project submission.