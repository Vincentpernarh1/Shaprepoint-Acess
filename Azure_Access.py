import asyncio
import os
import pandas as pd
from dotenv import load_dotenv

from azure.identity.aio import ClientSecretCredential
from msgraph import GraphServiceClient
from msgraph.generated.models.o_data_errors.o_data_error import ODataError
from msgraph.generated.sites.item.drives.drives_request_builder import DrivesRequestBuilder
from msgraph.generated.drives.item.items.item.workbook.worksheets.item.used_range.used_range_request_builder import UsedRangeRequestBuilder

# Load environment variables from .env file
load_dotenv()

# --- Configuration ---
TENANT_ID = os.getenv("TENANT_ID")
CLIENT_ID = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")


def get_graph_client() -> GraphServiceClient:
    """Creates and returns an authenticated GraphServiceClient."""
    print("Creating graph client...")
    credential = ClientSecretCredential(
        tenant_id=TENANT_ID,
        client_id=CLIENT_ID,
        client_secret=CLIENT_SECRET
    )
    return GraphServiceClient(credentials=credential, scopes=['https://graph.microsoft.com/.default'])


async def read_excel_data(graph_client: GraphServiceClient, drive_id: str, file_id: str) -> pd.DataFrame | None:
    """Reads data from an Excel file and returns it as a pandas DataFrame."""
    print("\nReading data from the first worksheet...")

    try:
        worksheets = await graph_client.drives.by_drive_id(drive_id).items.by_drive_item_id(file_id).workbook.worksheets.get()
        if not worksheets or not worksheets.value:
            print("❌ No worksheets found in the Excel file.")
            return None

        first_worksheet = worksheets.value[0]
        print(f"  - Reading from worksheet: '{first_worksheet.name}'")

        # Get used range
        used_range = await graph_client.drives.by_drive_id(drive_id) \
            .items.by_drive_item_id(file_id) \
            .workbook.worksheets.by_workbook_worksheet_id(first_worksheet.id) \
            .used_range.get()

        # Values can be in additional_data["values"] or .text
        values = None
        if "values" in used_range.additional_data:
            values = used_range.additional_data["values"]
        elif "text" in used_range.additional_data:
            values = used_range.additional_data["text"]

        if values:
            header = values[0]
            data = values[1:]

            df = pd.DataFrame(data, columns=header)
            df.replace("", None, inplace=True)  # Clean up empty strings
            print("✅ Successfully created pandas DataFrame.")
            return df
        else:
            print("  - The worksheet appears to be empty or has no data rows.")
            return None

    except ODataError as e:
        print(f"❌ Error reading Excel data: {e.error.message}")
        return None




async def find_and_read_excel_file(graph_client: GraphServiceClient, site_id: str) -> pd.DataFrame | None:
    """
    Finds a file by listing all drives (document libraries), finding the correct one by name,
    and then navigating through folders step-by-step.
    """
    print("\nAttempting to find and read 'Devolução de Notas.xlsx'...")
    
    path_segments = [
        "LLP Value Creation - LLP BR",
        "06 - GE",
        "RPA - NOTA DE DEVOLUCAO"
    ]
    file_name = "Devolução de Notas.xlsx"
    document_library_name = "Documents"

    try:
        # Use 'expand' to get the related 'root' object for each drive
        query_params = DrivesRequestBuilder.DrivesRequestBuilderGetQueryParameters(
            expand=["root"],
        )
        request_config = DrivesRequestBuilder.DrivesRequestBuilderGetRequestConfiguration(
            query_parameters=query_params,
        )
        drives = await graph_client.sites.by_site_id(site_id).drives.get(request_configuration=request_config)
        
        if not drives or not drives.value:
            print("❌ Could not find any document libraries on this site.")
            return None

        target_drive = next((d for d in drives.value if d.name and d.name.lower() == document_library_name.lower()), None)
        
        if not target_drive or not target_drive.id or not target_drive.root or not target_drive.root.id:
            available_drives = [d.name for d in drives.value]
            print(f"❌ Could not find a document library named '{document_library_name}' with complete root information.")
            print(f"   Available libraries are: {available_drives}")
            return None
        
        drive_id = target_drive.id
        print(f"✅ Found document library '{target_drive.name}' with ID: {drive_id}")

        current_folder_id = target_drive.root.id
        
        for segment in path_segments:
            print(f"  -> Searching for folder: '{segment}'")
            children = await graph_client.drives.by_drive_id(drive_id).items.by_drive_item_id(current_folder_id).children.get()
            found_folder = next((item for item in children.value if item.name.lower() == segment.lower()), None)
            
            if found_folder and found_folder.id:
                print(f"     Found it. ID: {found_folder.id}")
                current_folder_id = found_folder.id
            else:
                print(f"❌ FAILED: Could not find the folder named '{segment}' inside the previous folder.")
                return None
        
        print(f"\n  -> Searching for file '{file_name}' in the final folder...")
        final_folder_children = await graph_client.drives.by_drive_id(drive_id).items.by_drive_item_id(current_folder_id).children.get()
        excel_file = next((item for item in final_folder_children.value if item.name.lower() == file_name.lower()), None)

        if excel_file and excel_file.id:
            print(f"✅ Found Excel file: {excel_file.name} (ID: {excel_file.id})")
            return await read_excel_data(graph_client, drive_id, excel_file.id)
        else:
            print(f"❌ FAILED: Could not find the file '{file_name}' in the folder '{path_segments[-1]}'.")
            return None

    except ODataError as e:
        print(f"❌ An API error occurred during navigation: {e.error.message}")
        return None


async def main():
    """Main function to connect to Graph and read the file into a DataFrame."""
    site_id = "dpdhl.sharepoint.com,ee5c985f-a1cf-4ef9-9296-0c81b44ed0d7,0748cb8a-ac96-4110-83ce-810995ce0b15"
    graph_client = get_graph_client()

    try:
        print(f"Attempting to connect to SharePoint site: {site_id}")
        site = await graph_client.sites.by_site_id(site_id).get()
        print("✅ Authentication successful!")
        print(f"  - Connected to site: {site.name}")

        df = await find_and_read_excel_file(graph_client, site_id)
        
        if df is not None and not df.empty:
            print(f"\n--- DataFrame Info ---")
            print(f"Shape: {df.shape[0]} rows, {df.shape[1]} columns")
            print("\n--- DataFrame Head ---")
            print(df.head())
        else:
            print("\nCould not retrieve data or the file was empty.")

    except ODataError as e:
        print(f"❌ Operation failed: {e.error.message}")
    except Exception as ex:
        print(f"❌ An unexpected error occurred: {ex}")


if __name__ == "__main__":
    asyncio.run(main())