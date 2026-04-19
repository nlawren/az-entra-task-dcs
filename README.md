# Azure/Entra - Creation of Groups in Entra using Python and Terraform

## Introduction

This collection of terraform and python scripts is to validate and implement (and if necessary backout) a common request - create a number of groups in Entra based on a CSV file provided.

An example of the CSV file is included and includes the group name, description, type, mail alias, role status, group owner and group members.

## Prerequisites

The following is required to run these scripts:

- clone this git repository
- An installed Python with additional modules (csv etc and requests/msal for Microsoft graph usage) - detailed in pyproject.toml. Preferably using [uv](https://github.com/astral-sh/uv) to create a virtual environment with a `uv init` followed by a `uv sync` command. Then source the virtual environment as usual. Alternatively a simple pip install of the modules could be used - modules are listed in each python file if not using uv.
- Terraform [installed](https://developer.hashicorp.com/terraform/install) with a `terraform init` completed
- an Azure Service Principal registered in Entra ID App Registration.

Your Service Principal must have the following permissions:

| Operation                         | Required Microsoft Graph Permission  |
| --------------------------------- | -------------------------------------|
| Create/delete users and groups    |  Directory.ReadWrite.All             |
| Using the Assign To Role property |  RoleManagement.ReadWrite.Directory  |

After adding them, click **Grant admin consent**.

## Workflow

### Setup

- A working environment including a cloned git repository, Python and Terraform installed and the Python virtual environment functional with the necessary modules installed.
- a functional Azure Service Principle for Entra Python use with the following details in a .env file: CLIENT_ID, TENANT_ID and CLIENT_SECRET for use with the Python MSAL library module.
- Confirm the same Service Principle is configured for use with Terraform as well. Instructions are [here at this Microsoft Learn article](https://learn.microsoft.com/en-us/azure/developer/terraform/authenticate-to-azure-with-service-principle?tabs=bash) if required.

### Operation

The standard workflow for a change of this nature (with the assumption that the implementation is done under some form of change control):

- add the csv file to the repository root directory.
- Execute the `pre_validate_groups.py` script with parameters of the csv file name and the change number. This script will perform a number of validation checks for:
  - duplicate or invalid group names
  - invalid owners or members (including checking for simple email address misspelling)
  - confirming that the owners and members exist in the Entra directory
- the pre-validation script will then provide two output files:
  - pre_validated_groups.json - json input file for Terraform
  - pre_validation_report.json - a json file for use in change control pre change artifacts if required and/or a log of the prechecks completed for the change.
- if the pre-validation script completed successfully and you are in your change window (if necessary), you can now execute `terraform plan` which will check and confirm what terraform will create and action. It uses pre_validated_groups.json as the input.
- If `terraform plan` executed successfully with no errors, you can then implement the change with a `terraform apply`.
- Again if no errors, you can then run the post validation script `post_validation.py`. This will perform a validation of the following details:
  - all the groups have been created with the correct attributes, owners and members.
  - a change artefact directory will be created and the following files copied into it:
    - post_validation_diff.json - any differences noted in the groups or attributes
    - post_validation_report.json - report providing the change number, when the PIV script was run, the groups found and any missing or mismatched groups.
    - post_validation_summary.csv - a summary csv file for attaching to a change record for a PIV artefact if required.
    - a copy of the pre_validated_groups.json and pre_validation_report.json to store as change artefacts
    - a copy of the csv file for change artefact storage/reference.

### Errors

- If you experience any errors during the terraform apply process and terraform is unable to recover from the error, you can use the `rollback_groups.py` script. This will work from the pre_validated_groups.json data and remove any groups that have already been created. This is an additional backout/rollback method in case of issues. This will produce a report showing what it has deleted and any remaining issues that may require manual intervention.
- If you encounter a user validation error during running the pre-validation script and you are working in a test or development environment, there is an environment setup script in the `create_test_tenant_users` directory. This is for a test or dev environment where you need to validate the actual implementation scripts but the user data isn't setup in the test or dev environment. The `create_test_users.py` script will create all the necessary users for testing purposes to run the main scripts. The rollback script in the same directory will then remove those users when required. Further information on how to run this is in the same directory.
