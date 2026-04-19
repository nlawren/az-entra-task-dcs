# Azure/Entra - Creation of test users in Entra using Python

## Introduction

These two scripts are to create and then later delete the users required for the main scripts to run. This is intended for test and development environments to allow for easy testing of the group creation scripts.

## Prerequisites

These should already be available and installed from following the README.md in the parent directory. You may need to either create or confirm an existing Azure Service Principal for the environment is available.

- add the csv file from the repository main directory.
- add the necessary .env file with the same format as the parent directory. However add one additional field to the file: `TEST_USER_PASSWORD=YourSecurePasswordHere123!` changing the password as appropriate.

## Workflow

In order to create the test users:

- Execute the `create_test_users.py` script with a parameters of the csv file. This script will perform a number of validation checks for invalid owners or members (including checking for simple email address miss-spelling or spaces)
- The script will then create three output files:
  - unique_upns.json - a list of unique users created in json format.
  - user_creation_report.json - a summary of what the script did. This includes any errors or invalid email addresses.
  - created_users.csv - a csv file of the users created.

Deleting the test users:

Once the testing is completed, you can use the `rollback_test_users.py` script to remove any users created.

**NOTE** - if the create user script flagged any pre-existing users, remove them from the `unique_upns.json file` - this will prevent them from being removed.
