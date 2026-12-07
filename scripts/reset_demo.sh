#!/bin/bash
# Restores the demo before each run / recording take:
#  - copies the original CVs back into Data/Input/Applications
#  - deletes the Output folder that the robot created
# The website state is reset separately with the "Reset demo data" button.
cd "$(dirname "$0")/.." || exit 1
rm -rf Output
mkdir -p Data/Input/Applications
rm -f Data/Input/Applications/*
cp Data/Archive/Applications/* Data/Input/Applications/
echo "Reset done: $(ls Data/Input/Applications | wc -l | tr -d ' ') CVs in Data/Input/Applications, Output removed."
echo "Now click 'Reset demo data' on http://localhost:8010/ats.html"
