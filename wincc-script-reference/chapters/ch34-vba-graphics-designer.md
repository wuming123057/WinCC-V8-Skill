# 3.3 VBA in the Graphics Designer

**Manual pages**: 2075–2193

## Core Idea
VBA automates repetitive design-time work in Graphics Designer through its object model, events, and macros. It can adapt menus/toolbars, edit pictures/layers/objects, configure dynamics, and access supported external applications.

## Workflow
1. Choose global/project/picture VBA scope before editing.
2. Inspect the V8.1 object model for the exact object and member.
3. Use events or a menu/toolbar macro to invoke the automation deliberately.
4. Test on a copy of the picture/project; compare persistent changes and event forwarding.
5. Re-establish external references on another computer when importing code.

The manual includes object groups/custom objects, dynamics and triggers, event handling, and an Excel automation example. These are configuration-time operations, not Runtime action scripts.

## Event-Action Configuration

pp. 2167-2168 explicitly separate Runtime-triggered object actions from VBA editor event handlers. Read [the event-action contract and preview workflow](../references/vba-event-actions.md) before configuring VBS or C actions.

Object `Events(1)` is documented as mouse click for applicable objects; property `Events(1)` is "Upon change". Do not transfer an index's meaning between owners, and do not substitute button-down/up for a requested click.

Inspect existing actions and obtain batch approval before AddAction or source assignment. Use [source lookup](../references/source-manual.md) for exact automation members not already covered.

Manual examples for dynamics (pp. 2153-2166), event actions and direct connections (pp. 2167-2174), and triggers (pp. 2175-2178) are condensed in [code recipes](../references/code-recipes.md#configuration-time-vba). When `wincc-engineering` cannot do one of them, start from the [grafexe bridge](../references/grafexe-bridge.md).
