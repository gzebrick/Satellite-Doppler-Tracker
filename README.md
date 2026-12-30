Version History:

V1 = Original code with 5-digit limit on NORAD entries
V2 = Support for 5 or 6 digit NORAD entries
V3 = Enhanced with editable manually entered FAVORITES


Satellite Doppler Tracker -> OmniRig (v1.3.0) — User Guide

1. Overview

Satellite Doppler Tracker calculates real-time satellite positions and Doppler frequency shifts for your ground station and automatically tunes VFO-A on your transceiver through OmniRig twice per second.

Key Features

• Automatic Orbital Fetching: Downloads TLE and OMM JSON elements from CelesTrak, ARISS, AMSAT, and SatNOGS DB, with automatic local caching.
• 5-Digit, Alpha-5 & 6-Digit NORAD Support: Tracks legacy satellites as well as newly cataloged 100000+ objects.
• Favorites Manager: Save, edit, reorder, and quickly recall your favorite satellites and downlink frequencies.
• Persistent Settings: Automatically saves your coordinates, radio profile, OmniRig slot, active satellite, and favorites to sat_doppler_config.json in the same folder as the program.

<img width="576" height="637" alt="sattra" src="https://github.com/user-attachments/assets/d62e1924-b150-4c74-911f-a2b08bbdc52f" />

2. Prerequisites & First-Time Setup

1. Install and Configure OmniRig:
	• Ensure OmniRig is installed on your Windows PC and configured for your transceiver (e.g., Yaesu FT-991/FT-991A, Kenwood, or Icom) under Rig 1 or Rig 2.
	• Verify that your radio's CAT port, baud rate, and RTS/DTR settings match OmniRig's settings.
	• Close any other software that holds exclusive access to your radio's COM port (unless using a virtual serial port splitter).
2. Place the Executable in Its Own Folder:
	• Put SatDopplerTracker_v1.3.0.exe in a dedicated folder (for example, C:\HamRadio\SatDoppler\).
	• On first launch, the program creates two items in that folder:
		• sat_doppler_config.json (your saved settings and favorites)
		• tle_cache\ (cached orbital element files)

3. Step-by-Step Operating Instructions


Step 1: Enter Ground Station Coordinates

In the Ground Station Coordinates box at the top:
1. Latitude (°N): Enter your station latitude in decimal degrees (positive for North, negative for South).
2. Longitude (°E, neg for W): Enter your station longitude in decimal degrees (use a minus sign for West, e.g., -86.7816).
3. Elevation (m): Enter your height above sea level in meters.

Step 2: Select Radio & OmniRig Slot

In the Radio & OmniRig Configuration box:
1. Radio Profile: Choose your transceiver family from the dropdown.
2. OmniRig Slot: Select Rig 1 or Rig 2 to match the slot configured in OmniRig.
3. Check the status line directly below to confirm OmniRig detects your configured rig type.

Step 3: Choose a Satellite & Downlink Frequency

In the Satellite, Favorites & Downlink Frequency box:
1. Satellite: Open the dropdown to choose from:
	• ★ Saved Favorites (listed at the top)
	• Built-in Presets (ISS, SO-50, AO-91, PO-101, LilacSat-2, NOAA-19)
	• Custom Satellite (Enter 5 or 6-digit NORAD ID)
2. NORAD (for Custom Satellite): If you select Custom Satellite, type a 5-digit, 6-digit (100000+), or 5-character Alpha-5 NORAD ID into the NORAD box and press Enter to fetch its orbital data.
3. Downlink: Select a preset downlink frequency or choose Custom Frequency (MHz) and type the exact nominal downlink frequency into the Custom (MHz) box (e.g., 145.800000 or 437.800000).

Step 4: Verify Orbital Data

Watch the blue status line in Live Orbital & Doppler Telemetry:
• The program automatically fetches orbital elements whenever you change satellites.
• Once ready, it displays the source, satellite name, and epoch timestamp (e.g., Loaded (CelesTrak Amateur JSON): ISS (ZARYA) (Epoch: ...)).
• Refresh Elements: Click to force a fresh download from online sources.
• Paste TLE / OMM: Click if a newly launched satellite is not yet in public feeds or if you are offline. Paste either a 2-line/3-line TLE or CelesTrak/SatNOGS JSON into the popup window and click Load Elements.

Step 5: Start Live Doppler Tracking

1. Put your radio into the proper receive mode (e.g., FM, PKT, or USB) on VFO-A.
2. Click Start OmniRig Tracking.
3. The button changes to Stop OmniRig Tracking, and the telemetry panel updates every 0.5 seconds with:
	• Azimuth & Elevation (in degrees; positive elevation means the satellite is above your horizon)
	• Range (km) & Range Rate (km/s) (negative range rate = approaching; positive = receding)
	• Doppler Shift (Hz)
	• VFO-A Target (Hz) (rounded to the nearest 10 Hz and sent directly to your radio via OmniRig)
4. Click Stop OmniRig Tracking when the pass finishes to release VFO-A for manual tuning.

4. Managing Your Favorite Satellites


Saving Your Active Satellite as a Favorite

1. Select or enter the satellite, NORAD ID, and downlink frequency you want to save.
2. Click Save Favorite.
3. Enter or confirm the display name in the popup prompt and click OK.
4. The satellite immediately appears at the top of your Satellite dropdown with a ★ icon and is saved to sat_doppler_config.json.

Editing, Reordering, or Deleting Favorites

1. Click Edit Favorites to open the Manage Favorite Satellites window.
2. To Edit: Click an entry in Saved Favorites on the left, modify its Name, NORAD ID, Frequency (MHz), or Note on the right, and click Update Selected.
3. To Add New: Click Clear Form, fill in the fields on the right, and click Add as New Favorite.
4. To Reorder: Select a favorite and click Move Up or Move Down to change its position in your dropdown list.
5. To Delete: Select a favorite and click Delete.
6. Click Save & Close to apply all changes.

5. Troubleshooting Tips

• CelesTrak Timeout / Rate Limit: CelesTrak updates feeds every 2 hours and temporarily blocks rapid repeated downloads from the same IP. The program automatically uses cached group feeds (tle_cache\group_*.json) for 2+ hours to avoid rate limits and falls back to AMSAT, ARISS, SatNOGS DB, or local cache files.
• Radio Frequency Not Changing:
	• Confirm OmniRig works on its own and that the correct slot (Rig 1 vs. Rig 2) is selected.
	• Make sure the transceiver is not locked (LOCK button) or in memory mode instead of VFO mode.
• Backing Up Settings: Copy sat_doppler_config.json to back up your coordinates and entire favorites list, or move it to another PC alongside the .exe.
