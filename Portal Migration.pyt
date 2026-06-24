"""
File Name: ArcGIS Portal Migration.py
Description:
Developed By: Trystan Jasperson

Dependencies: 
    Run pip install pandas
    Run pip install openpyxl
    Run pip install arcgis
"""

import arcpy
from arcgis.gis import GIS
import pandas as pd
import sys
import os
import pathlib
import json
from urllib.parse import urlparse

import shutil
import tempfile

class Toolbox:
    def __init__(self):
        """Define the toolbox (the name of the toolbox is the name of the
        .pyt file)."""
        self.label = "Toolbox"
        self.alias = "toolbox"

        # List of tool classes associated with this toolbox
        self.tools = [Generate_Mapping_Excel, Update_Target_JSON, Download_JSON]


class Generate_Mapping_Excel:
    def __init__(self):
        self.label = "1. Generate Mapping Excel File"
        self.description = (
            "This tool scans the active ArcGIS Portal and generates or updates "
            "a structured Excel file. The Excel file contains portal metadata, "
            "including item IDs, URLs, and REST URLs for migration or analysis."
        )

    def getParameterInfo(self):
        mode = arcpy.Parameter(
            displayName="Mode (Create or Use Existing Excel File)",
            name="excel_mode",
            datatype="GPString",
            parameterType="Required",
            direction="Input"
        )
        mode.filter.type = "ValueList"
        mode.filter.list = ["Create New Excel File", "Use Existing Excel File"]
        mode.value = "Create New Excel File"

        existing_excel = arcpy.Parameter(
            displayName="Existing Excel File (.xlsx)",
            name="existing_excel",
            datatype="DEFile",
            parameterType="Optional",
            direction="Input"
        )
        existing_excel.filter.list = ['xlsx']

        output_folder = arcpy.Parameter(
            displayName="Output Folder (For New Excel File)",
            name="output_folder",
            datatype="DEFolder",
            parameterType="Optional",
            direction="Input"
        )

        file_name = arcpy.Parameter(
            displayName="New Excel File Name (e.g., my_portal_map.xlsx)",
            name="new_file_name",
            datatype="GPString",
            parameterType="Optional",
            direction="Input"
        )
        file_name.value = "portal_items.xlsx"

        portal_param = arcpy.Parameter(
            displayName="Current Active Portal (don't change)",
            name="active_portal",
            datatype="GPString",
            parameterType="Optional",
            direction="Output"
        )

        portal_alias = arcpy.Parameter(
            displayName="Alias for Active Portal (e.g., Dev, Staging, Prod)",
            name="portal_alias",
            datatype="GPString",
            parameterType="Required",
            direction="Input"
        )

        return [mode, existing_excel, output_folder, file_name, portal_param, portal_alias]

    def isLicensed(self):
        return True

    def updateParameters(self, parameters):
        mode = parameters[0].value
        is_new = mode == "Create New Excel File"

        parameters[1].enabled = not is_new  # Existing Excel file
        parameters[2].enabled = is_new      # Output folder
        parameters[3].enabled = is_new      # New file name

        portal_url = arcpy.GetActivePortalURL()
        if parameters[4].value != portal_url:
            parameters[4].value = portal_url

        return

    def updateMessages(self, parameters):
        mode = parameters[0].value

        if mode == "Create New Excel File":
            if not parameters[2].valueAsText:
                parameters[2].setErrorMessage("You must provide an output folder.")
            if not parameters[3].valueAsText:
                parameters[3].setErrorMessage("You must provide a new Excel file name.")
            elif not parameters[3].valueAsText.lower().endswith(".xlsx"):
                parameters[3].setErrorMessage("File name must end with .xlsx")
        else:
            if not parameters[1].valueAsText:
                parameters[1].setErrorMessage("You must provide a path to an existing Excel file.")

    def execute(self, parameters, messages):
        import os
        import pandas as pd
        import pathlib
        from arcgis.gis import GIS
        from urllib.parse import urlparse

        mode = parameters[0].value
        alias = parameters[5].valueAsText.strip()

        if mode == "Create New Excel File":
            folder = parameters[2].valueAsText
            file_name = parameters[3].valueAsText
            output_file = os.path.join(folder, file_name)
        else:
            output_file = parameters[1].valueAsText

        try:
            gis = GIS("pro")
            portal = arcpy.GetActivePortalURL()
            arcpy.AddMessage(f"Connected to portal: {portal}")
            arcpy.AddMessage(f"Logged in as: {gis.users.me.username}")
        except Exception as e:
            arcpy.AddError(f"Failed to connect to portal: {e}")
            raise

        try:
            items = gis.content.search(query="*", max_items=10000)
            arcpy.AddMessage(f"Total items found in portal: {len(items)}")
        except Exception as e:
            arcpy.AddError(f"Failed to fetch portal items: {e}")
            raise

        try:
            excelExists(output_file)
            with open(output_file, 'a'):
                arcpy.AddMessage("Verified Excel file is not locked.")
        except Exception as e:
            arcpy.AddError(f"Error accessing Excel file: {e}")
            raise

        try:
            df_portals = pd.read_excel(output_file, sheet_name="Portals", engine="openpyxl")
            df_data = pd.read_excel(output_file, sheet_name="Data", engine="openpyxl")

            # Check for alias conflicts
            if alias in df_portals["Alias"].dropna().tolist():
                existing = df_portals[df_portals["Alias"] == alias]
                if portal not in existing["Portal URLs"].values:
                    arcpy.AddError(f"The alias '{alias}' is already used for a different portal: {existing['Portal URLs'].values[0]}")
                    raise Exception("Alias conflict")

            # Add portal and alias if new
            if portal not in df_portals["Portal URLs"].values:
                new_row = {"Portal URLs": portal, "Alias": alias}
                df_portals = pd.concat([df_portals, pd.DataFrame([new_row])], ignore_index=True)

                df_data[f"{alias} \n ID"] = ""
                df_data[f"{alias} \n URL"] = ""
                df_data[f"{alias} \n REST URL"] = ""

                with pd.ExcelWriter(output_file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                    df_portals.to_excel(writer, sheet_name="Portals", index=False)
                    df_data.to_excel(writer, sheet_name="Data", index=False)

                arcpy.AddMessage(f"Portal '{portal}' added with alias '{alias}'.")

        except Exception as e:
            arcpy.AddError(f"Failed to read or update Excel sheets: {e}")
            raise

        try:
            match_count = 0
            new_count = 0

            for item in items:
                match = (df_data["Item Name"] == item.title) & (df_data["Item Type"] == item.type)

                rest_url = item.url
                if rest_url and rest_url.endswith(".json"):
                    rest_url = rest_url.rsplit("/", 1)[0]

                if match.any():
                    match_count += 1
                    df_data.loc[match, f"{alias} \n ID"] = item.id
                    df_data.loc[match, f"{alias} \n URL"] = f"{portal}home/item.html?id={item.id}"
                    df_data.loc[match, f"{alias} \n REST URL"] = rest_url
                else:
                    new_count += 1
                    new_row = {
                        "Item Name": item.title,
                        "Item Type": item.type,
                        f"{alias} \n ID": item.id,
                        f"{alias} \n URL": f"{portal}home/item.html?id={item.id}",
                        f"{alias} \n REST URL": rest_url
                    }
                    df_data = pd.concat([df_data, pd.DataFrame([new_row])], ignore_index=True)

            # Hostname row
            hostname = urlparse(portal).hostname
            match = (df_data["Item Name"] == "Portal") & (df_data["Item Type"] == "hostname")
            if match.any():
                df_data.loc[match, f"{alias} \n ID"] = hostname
                df_data.loc[match, f"{alias} \n URL"] = hostname
                df_data.loc[match, f"{alias} \n REST URL"] = hostname
            else:
                portal_row = {
                    "Item Name": "Portal",
                    "Item Type": "hostname",
                    f"{alias} \n ID": hostname,
                    f"{alias} \n URL": hostname,
                    f"{alias} \n REST URL": hostname
                }
                df_data = pd.concat([df_data, pd.DataFrame([portal_row])], ignore_index=True)

            # Save final data
            with pd.ExcelWriter(output_file, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                df_data.to_excel(writer, sheet_name="Data", index=False)

            arcpy.AddMessage(f"Updated {match_count} existing records.")
            arcpy.AddMessage(f"Added {new_count} new records.")
        except Exception as e:
            arcpy.AddError(f"Error processing portal items: {e}")
            raise

    def postExecute(self, parameters):
        return



class Download_JSON:
    def __init__(self):
        self.label = "2. Download Portal Item JSON and Metadata"
        self.description = (
            "This tool downloads the JSON and metadata of a portal item from the currently active portal. "
            "It updates the item's JSON using mappings from a provided Excel file, using defined portal aliases."
        )

    def getParameterInfo(self):
        portal_item = arcpy.Parameter(
            displayName="Portal Item ID or Full URL",
            name="portal_item",
            datatype="GPString",
            parameterType="Required",
            direction="Input"
        )

        output_folder = arcpy.Parameter(
            displayName="Backup Output Folder",
            name="output_folder",
            datatype="DEFolder",
            parameterType="Required",
            direction="Input"
        )

        updated_json_folder = arcpy.Parameter(
            displayName="Output Folder for Updated JSON",
            name="updated_json_folder",
            datatype="DEFolder",
            parameterType="Required",
            direction="Input"
        )

        excel_file = arcpy.Parameter(
            displayName="Mapping Excel File (.xlsx)",
            name="excel_file",
            datatype="DEFile",
            parameterType="Required",
            direction="Input"
        )
        excel_file.filter.list = ['xlsx']

        target_alias = arcpy.Parameter(
            displayName="Target Portal Alias",
            name="target_alias",
            datatype="GPString",
            parameterType="Required",
            direction="Input"
        )
        target_alias.filter.type = "ValueList"
        target_alias.filter.list = []

        portal_alias = arcpy.Parameter(
            displayName="Current Active Portal (don't change)",
            name="portal_alias",
            datatype="GPString",
            parameterType="Required",
            direction="Input"
        )

        return [portal_item, output_folder, updated_json_folder, excel_file, target_alias, portal_alias]

    def isLicensed(self):
        return True

    def updateParameters(self, parameters):
        excel_path = parameters[3].valueAsText
        target_alias_param = parameters[4]
        active_url = arcpy.GetActivePortalURL()
        if parameters[5].value != active_url:
            parameters[5].value = active_url

        if excel_path:
            try:
                df_portals = pd.read_excel(excel_path, sheet_name='Portals')
                df_portals = df_portals.dropna(subset=["Portal URLs", "Alias"])

                # Find alias for the active portal
                active_alias_row = df_portals[df_portals["Portal URLs"] == active_url]
                active_alias = active_alias_row["Alias"].values[0] if not active_alias_row.empty else None

                # Filter dropdown list
                available_aliases = df_portals["Alias"].tolist()
                if active_alias in available_aliases:
                    available_aliases.remove(active_alias)

                target_alias_param.filter.list = available_aliases
                if target_alias_param.value not in available_aliases:
                    target_alias_param.value = available_aliases[0] if available_aliases else None

            except Exception as e:
                arcpy.AddWarning(f"Failed to read aliases from Excel: {e}")
                target_alias_param.filter.list = []
                target_alias_param.value = None

    def updateMessages(self, parameters):
        return

    def execute(self, parameters, messages):
        item_input = parameters[0].valueAsText
        backup_output_folder = parameters[1].valueAsText
        updated_output_folder = parameters[2].valueAsText
        excel_path = parameters[3].valueAsText
        target_alias = parameters[4].valueAsText
        current_url = arcpy.GetActivePortalURL()

        gis = GIS("pro")

        # STEP 1: Get current alias from the Excel file
        try:
            df_portals = pd.read_excel(excel_path, sheet_name='Portals')
            df_portals = df_portals.dropna(subset=["Portal URLs", "Alias"])

            active_alias_row = df_portals[df_portals["Portal URLs"] == current_url]
            current_alias = active_alias_row["Alias"].values[0] if not active_alias_row.empty else None

            if not current_alias:
                arcpy.AddError(f"Alias not found for current portal: {current_url}")
                return

            if current_alias == target_alias:
                arcpy.AddError("Source and target aliases must be different.")
                return

        except Exception as e:
            arcpy.AddError(f"Failed to read current alias from Excel: {e}")
            raise

        # STEP 2: Fetch the portal item
        try:
            item_id = item_input.split("id=")[-1] if "https" in item_input else item_input
            item = gis.content.get(item_id)
            if not item:
                arcpy.AddError("Could not find portal item.")
                return
            arcpy.AddMessage(f"Found item: {item.title} ({item_id})")
        except Exception as e:
            arcpy.AddError(f"Failed to retrieve portal item: {e}")
            raise

        # STEP 3: Generate file names using aliases
        short_title = item.title[:10].replace(" ", "_")
        cap_letters = ''.join(filter(str.isupper, item.type))

        backup_filename = f"{short_title}_{cap_letters}_{current_alias}.json"
        updated_filename = f"{short_title}_{cap_letters}_{target_alias}.json"

        # STEP 4: Save original JSON
        try:
            item_data = item.get_data()
            backup_json_path = os.path.join(backup_output_folder, backup_filename)
            with open(backup_json_path, "w", encoding="utf-8") as f:
                json.dump(item_data, f, indent=4)
            arcpy.AddMessage(f"Original JSON saved to: {backup_json_path}")
        except Exception as e:
            arcpy.AddError(f"Failed to save original JSON: {e}")
            raise

        # STEP 5: Load the JSON string for replacements
        try:
            with open(backup_json_path, "r", encoding="utf-8") as f:
                updated_json_str = f.read()
        except Exception as e:
            arcpy.AddError(f"Failed to read backup JSON: {e}")
            raise

        # STEP 6: Perform replacement using Excel mappings
        try:
            df_data = pd.read_excel(excel_path, sheet_name='Data')

            id_map = dict(zip(
                df_data.get(f"{current_alias} \n ID", pd.Series()).fillna(""),
                df_data.get(f"{target_alias} \n ID", pd.Series()).fillna("")
            ))
            url_map = dict(zip(
                df_data.get(f"{current_alias} \n URL", pd.Series()).fillna(""),
                df_data.get(f"{target_alias} \n URL", pd.Series()).fillna("")
            ))
            rest_map = dict(zip(
                df_data.get(f"{current_alias} \n REST URL", pd.Series()).fillna(""),
                df_data.get(f"{target_alias} \n REST URL", pd.Series()).fillna("")
            ))

            replacements = {}
            replacements.update(id_map)
            replacements.update(url_map)
            replacements.update(rest_map)

            # Sort keys by length descending to prevent partial overlap issues
            sorted_replacements = dict(sorted(replacements.items(), key=lambda item: len(item[0]), reverse=True))

            for old, new in sorted_replacements.items():
                if old:
                    updated_json_str = updated_json_str.replace(old, new)

            # Also replace the base portal URL itself
            updated_json_str = updated_json_str.replace(current_url, df_portals[df_portals["Alias"] == target_alias]["Portal URLs"].values[0])

        except Exception as e:
            arcpy.AddError(f"Replacement mapping failed: {e}")
            raise

        # STEP 7: Save updated JSON
        try:
            updated_json_obj = json.loads(updated_json_str)
            updated_json_path = os.path.join(updated_output_folder, updated_filename)
            with open(updated_json_path, "w", encoding="utf-8") as f:
                json.dump(updated_json_obj, f, indent=4)
            arcpy.AddMessage(f"Updated JSON saved to: {updated_json_path}")
        except Exception as e:
            arcpy.AddError(f"Failed to save updated JSON: {e}")
            raise

        # STEP 8: Download metadata
        try:
            metadata_output_path = os.path.join(updated_output_folder, f"{short_title}_{cap_letters}_metadata")
            item.download_metadata(metadata_output_path)
            arcpy.AddMessage("Metadata downloaded.")

            metadata_file_path = os.path.join(metadata_output_path, "metadata.xml")
            if metadata_read_error(metadata_file_path):
                arcpy.AddWarning("Downloaded metadata may be invalid.")
        except Exception as e:
            arcpy.AddWarning(f"Failed to download metadata: {e}")


    def postExecute(self, parameters):
        return


class Update_Target_JSON:
    def __init__(self):
        self.label = "3. Update Target Portal Item JSON"
        self.description = (
            "Pushes a new description JSON and optional metadata XML to a portal item in the currently "
            "logged-in ArcGIS portal. Optionally backs up the current item's JSON and metadata first."
        )

    def getParameterInfo(self):
        portal_item = arcpy.Parameter(
            displayName="Portal Item ID or Full URL",
            name="portal_item",
            datatype="GPString",
            parameterType="Required",
            direction="Input"
        )

        output_folder = arcpy.Parameter(
            displayName="Backup Output Folder",
            name="output_folder",
            datatype="DEFolder",
            parameterType="Required",
            direction="Input"
        )

        description_json = arcpy.Parameter(
            displayName="New Description JSON File (.json)",
            name="description_json",
            datatype="DEFile",
            parameterType="Required",
            direction="Input"
        )
        description_json.filter.list = ['json']

        metadata_json = arcpy.Parameter(
            displayName="Metadata XML File (.xml) [Optional]",
            name="metadata_json",
            datatype="DEFile",
            parameterType="Optional",
            direction="Input"
        )
        metadata_json.filter.list = ['xml']

        excel_file = arcpy.Parameter(
            displayName="Mapping Excel File (.xlsx)",
            name="excel_file",
            datatype="DEFile",
            parameterType="Required",
            direction="Input"
        )
        excel_file.filter.list = ['xlsx']

        source_alias = arcpy.Parameter(
            displayName="Source Portal Alias",
            name="source_alias",
            datatype="GPString",
            parameterType="Required",
            direction="Input"
        )
        source_alias.filter.type = "ValueList"
        source_alias.filter.list = []

        # NEW: Output active portal alias (read-only)
        portal_alias_param = arcpy.Parameter(
            displayName="Current Active Portal (don't change)",
            name="active_portal_alias",
            datatype="GPString",
            parameterType="Optional",
            direction="Output"
        )

        check_if_backup = arcpy.Parameter(
            displayName="Back Up Existing Portal Item Data?",
            name="check_if_backup",
            datatype="GPBoolean",
            parameterType="Required",
            direction="Input"
        )
        check_if_backup.value = False

        return [
            portal_item,
            output_folder,
            description_json,
            metadata_json,
            excel_file,
            source_alias,
            portal_alias_param,
            check_if_backup
        ]

    def isLicensed(self):
        return True

    def updateParameters(self, parameters):
        excel_path = parameters[4].valueAsText
        source_alias_param = parameters[5]
        active_alias_param = parameters[6]

        try:
            current_url = arcpy.GetActivePortalURL()
            df_portals = pd.read_excel(excel_path, sheet_name='Portals')
            df_portals = df_portals.dropna(subset=["Portal URLs", "Alias"])

            # Determine alias of the active portal
            active_alias_row = df_portals[df_portals["Portal URLs"] == current_url]
            active_alias = active_alias_row["Alias"].values[0] if not active_alias_row.empty else "UNKNOWN"

            active_alias_param.value = active_alias  # Update read-only parameter

            # Build alias list, excluding active
            alias_list = df_portals["Alias"].tolist()
            if active_alias in alias_list:
                alias_list.remove(active_alias)

            source_alias_param.filter.list = alias_list
            if source_alias_param.value not in alias_list:
                source_alias_param.value = alias_list[0] if alias_list else None

        except Exception as e:
            arcpy.AddWarning(f"Failed to populate portal alias list: {e}")
            source_alias_param.filter.list = []
            source_alias_param.value = None
            active_alias_param.value = "UNKNOWN"

    def updateMessages(self, parameters):
        return

    def execute(self, parameters, messages):
        item_input = parameters[0].valueAsText
        backup_folder = parameters[1].valueAsText
        description_file = parameters[2].valueAsText
        metadata_file = parameters[3].valueAsText
        prev_portal = parameters[4].valueAsText
        execute_backup = parameters[5].value

        try:
            gis = GIS("pro")
            portal = arcpy.GetActivePortalURL()
            arcpy.AddMessage(f"Connected to portal: {portal}")
            arcpy.AddMessage(f"Logged in as: {gis.users.me.username}")
        except Exception as e:
            arcpy.AddError(f"Portal login failed: {e}")
            raise

        # Extract item id and get the item
        try:
            item_id = item_input.split("id=")[-1] if "https" in item_input else item_input
            item = gis.content.get(item_id)
            if not item:
                arcpy.AddError("Could not find portal item with that ID or URL.")
                return
            arcpy.AddMessage(f"Working with item: {item.title} ({item_id})")
        except Exception as e:
            arcpy.AddError(f"Failed to retrieve portal item: {e}")
            raise

        # Backup JSON and metadata if requested
        if execute_backup:
            try:
                # Backup JSON
                item_data = item.get_data()
                json_backup_path = os.path.join(backup_folder, f"{item_id}_data.json")
                with open(json_backup_path, "w", encoding="utf-8") as f:
                    json.dump(item_data, f, indent=4)
                arcpy.AddMessage(f"Backed up JSON to: {json_backup_path}")

                # Backup Metadata
                if metadata_file:
                    metadata_backup_folder = os.path.join(backup_folder, f"{item_id}_metadata")
                    item.download_metadata(metadata_backup_folder)
                    meta_file_path = os.path.join(metadata_backup_folder, "metadata.xml")
                    if metadata_read_error(meta_file_path):
                        arcpy.AddWarning("Source metadata not validated correctly.")
            except Exception as e:
                arcpy.AddWarning(f"Backup failed: {e}")

        # Update JSON data
        try:
            with open(description_file, "r", encoding="utf-8") as f:
                new_json_data = json.load(f)
            item.update(data=new_json_data)
            arcpy.AddMessage("Data JSON updated successfully.")
        except Exception as e:
            arcpy.AddError(f"Failed to update description JSON: {e}")
            raise

       
        # Push metadata if provided
        if metadata_file:
            try:
                if not metadata_read_error(metadata_file):
                    arcpy.AddMessage("Pushing metadata XML...")
                    item.update(
                        item_properties={'typeKeywords': 'Metadata'},
                        metadata=metadata_file
                    )
                    arcpy.AddMessage("Metadata updated successfully.")
                else:
                    arcpy.AddWarning("Metadata was not valid and was skipped.")
            except Exception as e:
                arcpy.AddWarning(f"Failed to update metadata: {e}")

        # Replace tags if previous portal tag exists
        try:
            if prev_portal in item.tags:
                item.tags = [portal if tag == prev_portal else tag for tag in item.tags]
                item.update(item_properties={'tags': ','.join(item.tags)})
                arcpy.AddMessage(f"Replaced tag '{prev_portal}' with '{portal}'")
        except Exception as e:
            arcpy.AddWarning(f"Failed to update item tags: {e}")

        return

    def postExecute(self, parameters):
        return


#-------Helper Functions-------#
def metadata_read_error(path):
    """
    Checks if the metadata XML file contains an error indicating that metadata is missing or invalid.

    Parameters:
        path (str): Full file path to the metadata XML file.

    Returns:
        bool: True if a "Metadata for item not found" error is detected, False otherwise.

    This function reads the metadata file as plain text and searches for a specific error string
    that indicates the metadata was not found or not generated. It is useful for pre-validation
    before attempting to push metadata to a portal item.
    """
    search_text = "Metadata for item not found"

    try:
        with open(path, "r", encoding="utf-8") as f:
            xml_text = f.read()

        if search_text in xml_text:
            arcpy.AddMessage(f"Metadata Error: Confirm that the source metadata is validated.")
            return True
    except Exception as e:
        arcpy.AddMessage(f"Error reading metadata file at {path}: {e}")
        return True  # Fail-safe: treat unreadable files as an error

    return False


def createExcel(path):
    """
    Creates a new Excel file with two sheets: 'Portals' and 'Data'.

    Parameters:
        path (str or Path): Full path to the Excel file to be created.

    Returns:
        None

    The 'Portals' sheet contains a single column: 'Portal URLs'.
    The 'Data' sheet is structured with two columns: 'Item Name' and 'Item Type'.
    This function is typically used to generate a new template for mapping portal items.
    """
    df_sheet1 = pd.DataFrame(columns=["Portal URLs", "Alias"])
    df_sheet2 = pd.DataFrame(columns=["Item Name", "Item Type"])

    try:
        with pd.ExcelWriter(path, engine="openpyxl", mode="w") as writer:
            df_sheet1.to_excel(writer, sheet_name="Portals", index=False)
            df_sheet2.to_excel(writer, sheet_name="Data", index=False)
        arcpy.AddMessage(f"{path} has been created.")
    except Exception as e:
        arcpy.AddError(f"Failed to create Excel file: {e}")

def excelExists(path):
    """
    Checks if the given Excel file exists. If not, creates a new Excel file using `createExcel()`.

    Parameters:
        path (str or Path): Full path to the Excel file to check.

    Returns:
        bool: True if the file already existed, False if it was newly created.
    """
    file_path = pathlib.Path(path)
    exists = file_path.exists()

    if exists:
        arcpy.AddMessage(f"{file_path} exists.")
    else:
        arcpy.AddMessage(f"{file_path} does not exist. Creating new Excel file...")
        createExcel(file_path)

    return exists


def replace_in_string_ordered(s, replacements):
    """
    Replaces all occurrences of keys in the replacements dictionary within the input string.

    Parameters:
        s (str): The original string to process.
        replacements (dict): A dictionary where each key will be replaced by its corresponding value.

    Returns:
        str: The updated string with replacements applied in order.

    This is used primarily to replace portal IDs, URLs, or REST paths within JSON strings.
    """
    for old, new in replacements.items():
        if old in s:
            s = s.replace(old, new)
    return s


def replace_all_in_json_ordered(obj, replacements):
    """
    Recursively traverses a JSON object (dict, list, or string) and replaces strings
    using the provided replacement dictionary.

    Parameters:
        obj (dict, list, or str): The JSON object to traverse and update.
        replacements (dict): A dictionary where each key will be replaced by its corresponding value.

    Returns:
        dict, list, or str: A new JSON structure with replacements applied.

    This function is useful for ensuring that portal-specific IDs or URLs are updated
    when migrating content between ArcGIS environments.
    """
    if isinstance(obj, dict):
        new_dict = {}
        for k, v in obj.items():
            new_key = k
            if isinstance(k, str):
                new_key = replace_in_string_ordered(new_key, replacements)
            new_dict[new_key] = replace_all_in_json_ordered(v, replacements)
        return new_dict
    elif isinstance(obj, list):
        return [replace_all_in_json_ordered(i, replacements) for i in obj]
    elif isinstance(obj, str):
        return replace_in_string_ordered(obj, replacements)
    else:
        return obj
