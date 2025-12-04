# Agenda - Build Repo for GitHub Actions

This repo contains the application and workflow to build a Windows executable (Agenda.exe) using GitHub Actions.

How to use:
1. Create a new GitHub repository.
2. Upload all files from this ZIP to the repo root (or push via git).
3. Go to the Actions tab and run the "Build Agenda EXE (Windows)" workflow (or push to main).
4. Wait for the workflow to finish and download the artifact named 'Agenda-exe'.

The executable will be built on a Windows runner and will include Agenda.xlsx bundled.
