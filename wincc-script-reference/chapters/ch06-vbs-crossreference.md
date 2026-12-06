# 1.6 Use of CrossReference

**Manual pages**: 29–30

## Core Idea
CrossReference helps locate tag usage and supports replacing tag links in Graphics Designer tag-triggered actions. It is useful for impact analysis and controlled refactoring.

## Practical Workflow
1. Search for the tag before renaming, replacing, or changing its use.
2. Review all discovered application points; distinguish actual script references from configured tag links.
3. Use the replacement operation only after validating the target tag and intended subset of references.
4. Re-run the reference check after the edit.

## Boundary
ANSI-C actions have explicit tag/picture declaration requirements for CrossReference; see [C action coding rules](ch29-c-actions.md). Do not assume an unrecognized textual reference is safe to change.
