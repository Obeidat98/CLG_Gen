import datetime
import json
from pathlib import Path
import PySimpleGUI as sg  # Python GUI
from docxtpl import DocxTemplate  # Used to write to the Template
from docx2pdf import convert  # Used to convert from docx to pdf
from docx import Document
from docx.shared import Inches

#region CONFIGURATION

# Function to load configuration data
def load_config():
    if Path(CONFIG_FILE).exists():
        with open(CONFIG_FILE, "r") as file:
            return json.load(file)
    return {}

# Function to save configuration data
def save_config(config):
    with open(CONFIG_FILE, "w") as file:
        json.dump(config, file)

# File path for the configuration file
CONFIG_FILE = "config.json"
config = load_config()  # Load configuration data
template_directory = config.get("TEMPLATE_DIRECTORY", "")
template_path = config.get("TEMPLATE_PATH", "")
output_folder = config.get("OUTPUT_FOLDER", "")

#endregion ---------------------------------------------------------------------------------------------------------


#region DOCUMENT

doc = None
if template_path:
    doc = DocxTemplate(template_path)

#endregion ---------------------------------------------------------------------------------------------------------

#region WINDOW & LAYOUT

# Dictionary to store full paths of the templates
template_files_dict = {}

def update_template_dropdown(directory):
    global template_files_dict
    template_files_dict = {str(template.name): str(template) for template in Path(directory).glob("*.docx")}
    return list(template_files_dict.keys())

# Initialize the template files based on the imported folder path from the configuration file
if template_directory:
    template_files = update_template_dropdown(template_directory)
else:
    template_files = []

# Options for skills
skill_options = ["Python Programmierung", "C Programmierung", "Datenanalyse", "Machinelernen", "Softwareentwicklung", "Power Platform", "C/C++", "MATLAB/SIMULINK", "Forschung", "Entwicklung", "Prüfung", "Automatisierung", "Solidworks", "3D CAD"]

layout = [
    [
        sg.Column([

            [sg.Column([
                # Template Directory #
                [sg.Text("Template Directory:", tooltip="Click to select the template directory")],
                # Template Path #
                [sg.Text("Template Path:", tooltip="Select the template path")],
                # Output Folder #
                [sg.Text("Output Folder:", tooltip="Click to select the output folder")],

            ], element_justification='left', justification='left'),

            sg.Column([
                # Template Directory #
                [sg.Input(key="TEMPLATE_DIRECTORY", default_text=template_directory, enable_events=True), sg.FolderBrowse("Browse", target="TEMPLATE_DIRECTORY")],
                # Template Path #
                [sg.Combo(template_files, key="TEMPLATE_PATH", size=(52,1), enable_events=True, readonly=True, default_value=template_path)],
                # Output Folder #
                [sg.Input(key="OUTPUT_FOLDER", default_text=output_folder, enable_events=True), sg.FolderBrowse("Browse", target="OUTPUT_FOLDER")],
                
                ], element_justification='right')],

            # Horizontal Separator
            [sg.HorizontalSeparator()],

            [sg.Column([
                
                [sg.Text("Contract Start Date:", tooltip="Enter the Contract Start Date")],

                [sg.Text("Client Company Name:", tooltip="Enter the name of the Company")],
                [sg.Text("Client Company Country:", tooltip="Enter the Country of the company")],
                [sg.Text("Client Company Registration Address:", tooltip="Enter the Company Registration Address")],
                [sg.Text("Client Company Registration Number:", tooltip="Enter the Company Registration Number")],

                [sg.Text("Client Representative Salutation:", tooltip="Enter the Representative Salutation")],
                [sg.Text("Client Representative Name:", tooltip="Enter the Representative Name")],
                [sg.Text("Client Representative Position:", tooltip="Enter the Representative Position")],

                [sg.Text("QTES Signature Name:", tooltip="Enter the QTES Representative Name")],
                [sg.Text("QTES Signature Date:", tooltip="Enter the Signature Date")],
                [sg.Text("QTES Signature:", tooltip="Select the Signature")],

            ], element_justification='left', justification='left'),

                sg.Column([

                    [sg.Input(key='Contract_Start_Date', size=(20, 1)), 
                    sg.CalendarButton('Select Date', 
                       close_when_date_chosen=True, 
                       target='Contract_Start_Date', 
                       format='%Y-%m-%d',  # Format to only include the date
                       location=(0, 0))],

                    [sg.Input(key="Client_Company_Name")],
                    [sg.Input(key="Client_Company_Country", default_text="Jordan")],
                    [sg.Input(key="Client_Company_Registration_Address")],
                    [sg.Input(key="Client_Company_Registration_Number")],

                    [sg.Radio('Mr.', "Salutation", default=True, key="MALE", tooltip="Select if the Client is male"),
                     sg.Radio('Ms.', "Salutation", key="FEMALE", tooltip="Select if the Client is female")],
                    [sg.Input(key="Client_Representative_Name")],
                    [sg.Input(key="Client_Representative_Position")],

                    [sg.Input(key="QTES_Signature_Name")],

                    [sg.Input(key='QTES_Signature_Date', size=(20, 1)), 
                    sg.CalendarButton('Select Date', 
                       close_when_date_chosen=True, 
                       target='QTES_Signature_Date', 
                       format='%Y-%m-%d',  # Format to only include the date
                       location=(0, 0))],

                    [sg.Input(key='QTES_Signature', size=(20, 1)), 
                    sg.FileBrowse('Select Signature', file_types=(("Image Files", "*.png;*.jpg;*.jpeg;*.gif"),))],  # Filters for image files
                    

                ], element_justification='left')],

            # Horizontal Separator
            [sg.HorizontalSeparator()],
            # Buttons #
            [sg.Button("Generate Contract (DOCX)", tooltip="Click to generate Contract in DOCX format"), 
             sg.Button("Generate Contract (PDF)", tooltip="Click to generate Contract in PDF format"), 
             sg.Button("Clear Form", tooltip="Click to clear the form"), sg.Exit()],
        ], element_justification='left')
    ]
]

window = sg.Window("ePIL Contract Generator", layout, element_justification="right", resizable=False, progress_bar_color="green")

#endregion ---------------------------------------------------------------------------------------------------------

#region CHECKING LOOP

while True:
    event, values = window.read()
    if event == sg.WIN_CLOSED or event == "Exit":
        break

    # Check which document type is requested
    if event == "Generate Contract (DOCX)":
        generate_docx = True
    elif event == "Generate Contract (PDF)":
        generate_docx = False
    else:
        generate_docx = None

    # Perform all the mutual actions to the DOCX & PDF Generation
    if generate_docx is not None:
        
        #region GENERATE Contract
        if doc is not None and output_folder:
            # Render the template
            doc.render(values)
    
            # Loop through paragraphs and replace placeholder with image
            for paragraph in doc.paragraphs:
                print("Entered For Loop")
                if '{{QTES_Signature}}' in paragraph.text:
                    # Replace the placeholder text with an image
                    paragraph.text = paragraph.text.replace('{{QTES_Signature}}', '')  # Remove the placeholder
                    print("Removed Placeholder")
                    run = paragraph.add_run()  # Add a new run to insert the image
                    run.add_picture(values['QTES_Signature'], width=Inches(2))  # Set the image width (customize as needed)
                    print("Added Picture")

            output_path = Path(output_folder) / f"ePIL_Contract_{values['Client_Company_Name']}_{values['Contract_Start_Date']}"
            # Check which file type is requested to be generated
            if generate_docx:
                output_path = output_path.with_suffix(".docx")
            else:
                output_path = output_path.with_suffix(".pdf")

            # Check if the file already exists
            if output_path.exists():
                sg.popup_error("File already exists in the output folder.")
            else:
                # Save the file
                if generate_docx:
                    doc.save(output_path)
                else:
                    output_docx_path = output_path.with_suffix(".docx")
                    doc.save(output_docx_path)
                    convert(output_docx_path, output_path)
                    # Delete the intermediate DOCX file
                    output_docx_path.unlink()
                sg.popup("File saved", f"File has been saved here: {output_path}")
        else:
            sg.popup_error("Please select a template path and output folder.")
        #endregion

    #region CLEAR FORM
    elif event == "Clear Form":
        window["Contract_Start_Date"].update('')
        window["Client_Company_Name"].update('')
        window["Client_Company_Country"].update('')
        window["Client_Company_Registration_Address"].update('')
        window["Client_Company_Registration_Number"].update('')
        window["Salutation"].update('')
        window["Client_Representative_Name"].update('')
        window["Client_Representative_Position"].update('')
        window["QTES_Signature_Name"].update('')
        window["QTES_Signature_Date"].update('')
        window['QTES_Signature'].update('')
        window['MALE'].update(True)
        window['FEMALE'].update(False)
        
    #endregion

    #region ONCHANGE_PATH
    elif event == "TEMPLATE_PATH":
        template_filename = values["TEMPLATE_PATH"]
        template_path = template_files_dict.get(template_filename, "")
        if template_path.endswith(".docx"):
            doc = DocxTemplate(template_path)
            print(template_path)
        else:
            sg.popup_error("Please select a .docx file.")

    elif event == "TEMPLATE_DIRECTORY":
        template_directory = values["TEMPLATE_DIRECTORY"]
        template_files = update_template_dropdown(template_directory)
        window["TEMPLATE_PATH"].update(values=template_files)
        print(template_files[0])

    elif event == "OUTPUT_FOLDER":
        output_folder = values["OUTPUT_FOLDER"]
    #endregion


#endregion ---------------------------------------------------------------------------------------------------------

#region CONFIGURATION

# Save the last selected template directory, template path, and output folder to the configuration file
config["TEMPLATE_DIRECTORY"] = template_directory
config["TEMPLATE_PATH"] = template_path
config["OUTPUT_FOLDER"] = output_folder
save_config(config)

#endregion ---------------------------------------------------------------------------------------------------------

window.close()
