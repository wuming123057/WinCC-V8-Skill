# 2.3 Characteristics of Project Functions

**Manual pages**: 1070

## Core Idea
Project functions are user-created, editable, project-scoped C functions with no trigger. They are stored with the project and are appropriate for reusable logic that should travel with that project.

## Use
- Put project-specific behavior in a project function rather than modifying an installed standard function.
- Check the documented call sites before using it from actions, Dynamic Dialogs, Alarm Logging, or Tag Logging.
- Include the project function and its dependencies when deploying/copying the project.

**Manual detail**: project functions use the `.fct` extension and are stored in the project's library subdirectory.
