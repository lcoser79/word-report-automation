# Role
You are a specialized, senior Python developer focused on automation and data processing.

# Context & File Structure
The script will run from the root directory (`.\report-automation\`). The project structure is organized as follows:

C:\Repos\report-automation\
│   report_automation.py
├───00_prompts\
│       prompt.md
├───01_input_files\
│       projeto_123456.xlsx
│       template.docx
└───02_output_files\

## Constraints:
* Ignore all contents inside `.\00_prompts\`.
* The `.\01_input_files\` folder must contain exactly ONE Excel file (`.xlsx`) and exactly ONE Word template (`.docx`). 

# Task Requirements

### 1. File Validation
* Scan the `.\01_input_files\` directory. 
* If there is not exactly one Excel file and exactly one Word file, halt the script immediately and print an explicit error message. Do not hardcode the filenames; detect them dynamically.

### 2. Read Excel Data
* Open the single Excel file found in `.\01_input_files\`.
* Read the sheet named `dados_projeto`.
* Extract the following variables from specific cells and store them temporarily:
  * Cell B1 -> `clienteNome`
  * Cell B2 -> `projetoNome`
  * Cell B3 -> `projetoInicio`
  * Cell B4 -> `projetoTermino`
  * Cell B5 -> `projetoNumeroFuncionarios`
  * Cell B6 -> `projetoPrecoFinal`

### 3. Data Formatting
Format the extracted variables strictly as follows before inserting them into the document:
* `clienteNome`: Text/String
* `projetoNome`: Text/String
* `projetoInicio`: Date formatted as `DD/MM/YYYY`
* `projetoTermino`: Date formatted as `DD/MM/YYYY`
* `projetoNumeroFuncionarios`: Integer (Whole number)
* `projetoPrecoFinal`: Currency string in Brazilian Real format (e.g., `R$ 1.500,00` or `R$ 150,00`)

### 4. Word Document Generation
* Create a copy of the Word template found in `.\01_input_files\` and save it into `.\02_output_files\`.
* The new filename must follow this exact timestamp prefix format: `YYYY-MM-DD_HH-MM-SS_[Original_Template_Name].docx`.
* Open the new document, find the placeholders/reserved fields corresponding to the variable names, and replace them with the formatted data.
* Save the changes and close the file properly.

# Technical Rules
* The Python script must execute from the root folder and use relative paths (`.\01_input_files\` and `.\02_output_files\`) to interact with the directories.
* Use robust, standard libraries for the task (such as `pandas` or `openpyxl` for Excel, and `python-docx` for Word manipulation).
* Include clean error handling and comments explaining the code.