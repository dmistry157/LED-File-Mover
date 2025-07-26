# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

This is a Python project for SharePoint document management, specifically for sorting and organizing documents. The main functionality is implemented in `SharepointDocSorter.py`.

## Architecture

The project uses Microsoft Authentication Library (MSAL) to authenticate with Microsoft Graph API for SharePoint access. Authentication is handled through Azure AD using the confidential client application flow with:

- Tenant ID, Client ID, and Client Secret stored in environment variables
- Authority URL constructed from tenant ID
- Microsoft Graph scope for SharePoint access

## Environment Setup

The project requires a `.env` file with the following variables:
- `TENANT_ID`: Azure AD tenant identifier  
- `CLIENT_ID`: Application (client) ID from Azure AD app registration
- `CLIENT_SECRET`: Client secret from Azure AD app registration

## Dependencies

The project uses:
- `msal`: Microsoft Authentication Library for Python
- `python-dotenv`: For loading environment variables from .env file

## Running the Code

Execute the main script:
```bash
python SharepointDocSorter.py
```

This will authenticate with Microsoft Graph and output an access token for SharePoint operations.