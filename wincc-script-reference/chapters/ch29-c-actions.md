# 2.13 Creating and Editing Actions

**Manual pages**: 1114–1136

## Core Idea
C action behavior is determined by both its code and trigger/assignment. Global and local actions have different execution scope; actions need at least one trigger.

## CrossReference Coding Rule
The action begins with dedicated tag and picture declaration sections. Put only declarations in those sections, using the documented aliases, then use the aliases in WinCC calls. Example shape:

```c
// WINCC:TAGNAME_SECTION_START
#define ApcTagName1 "TagName1"
// WINCC:TAGNAME_SECTION_END
```

Do not remove the generated action framework/header. Compile and save after editing. Check trigger type, authorization, export/import, and target computer scope when deploying.

**Reference**: the coding rule is p. 1117; timer/tag trigger steps are pp. 1128–1131.
