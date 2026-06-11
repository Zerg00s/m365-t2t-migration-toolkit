# Discovery scripts

The commands executed here use  pac cli and listed below:

## Environment-pac-cli.ps1

- pac env list-settings --environment $environment
- pac pages list --environment $environment
- pac solution list --environment $environment
- pac canvas list --environment $environment
- pac connector list --environment $environment
- pac connection list --environment $environment

## Tenant-pac-cli.ps1

Commands included:
      - pac admin list
      - pac admin list-service-principal
      - pac admin status
      - pac env list
      - pac application list

## Dataverse-pac-cli-fetchXml.ps1

-------------------------------------------------------

- Retrieves a list of model driven apps
- requires xml file : modeldrivenAppsFetchXml.xml where the fetchxml query is defined.

## Requirements

 Accounts need to have the following:

1. Microsoft Entra ID Role: Power Platform Admin
2. Power Platform Environment Scanned:  System Administrator

## Using PAC CLI

1. Ref: https://learn.microsoft.com/en-us/power-platform/developer/cli/introduction?tabs=windows
2. Make sure the path to the pac cli is in the system environments.
3. Useful commands:
`pac auth create` Create and store authentication profiles on this computer
`pac auth list`  List the authentication profiles stored on this computer
`pac auth select` Select which authentication profile should be active
`pac auth who`  Display information about currently selected authentication profile - important to validate before running the scripts
