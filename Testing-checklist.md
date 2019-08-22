1. [UI](#ui)
    1. [Global Search](#global-search)
       1. [Mouse control](#mouse-control)
       2. [Keyboard control](#keyboard-control)
    2. [Ribbon](#ribbon)
       1. [Check it appears on start-up/load](#check-it-appears-on-start-upload)
       2. [Enable the BHoM](#enable-the-bhom)
       3. [Check the Components](#check-the-components)
2. 

# UI 

## Global Search

First [enable the BHoM](#enable-the-bhom) before attempting these checks

### Mouse control

#### Selection

1. press `Ctrl`+`Shift`+`b`
2. search for a method
3. select with one with the mouse
4. check that corresponding excel formula is placed in the selected cell

#### Dismissal

1. press `Ctrl`+`Shift`+`b`
2. (optionally) search for a method
3. click elsewhere on the screen
4. search window should disappear

### Keyboard control

#### Selection

1. press `Ctrl`+`Shift`+`b`
2. search for a method
3. move down and up in the menu with arrow keys
4. press enter
5. check that corresponding excel formula is placed in the selected cell

#### Dismissal

1. press `Ctrl`+`Shift`+`b`
2. (optionally) search for a method
3. press `Esc`
4. search window should disappear

## Ribbon

### Check it appears on start-up/load

1. Start Excel
2. Check there is a tab in the ribbon called "BHoM". ![](img/ribbon-tab.png)
3. Check that it is populated with an Enable BHoM button and help buttons

![](img/ribbon-layout-unloaded.png)

### Enable the BHoM

1. Navigate to BHoM ribbon tab ![](img/ribbon-tab.png)
2. Click "Enable BHoM"
3. Wait — Excel will hang until the BHoM is loaded, this should take around 30 seconds but possibly a little longer
4. The ribbon should now be populated with BHoM categories and components like this: 

![](img/ribbon-layout-loaded.png)

### Check the components

The components should be as follows (In no particular order):

| Adapter                      | Engine                       | oM                           |
| ---------------------------- | ---------------------------- | ---------------------------- | 
| Delete (button)              | Compute (menu)               | Create Date (menu)           |
| Pull (button)                | Convert (menu)               | Create Custom (menu)         |
| Push (button)                | Modify (menu)                | CreateDictionary (button)    |
| Execute (button)             | Query (menu)                 | Create Enum (menu)           |
| Move (button)                | ---                          | Create Object (menu)         |
| Update Property (button)     | Explode (button)             | Create Type (menu)           |
| ---                          | GetInfo (button)             |                              |
| Create Adapter (menu)        | GetProperty (button)         |                              |
| Create Request (menu)        | SetProperty (button)         |                              |
|                              | ---                          |                              |
|                              | FromJson (button)            |                              |
|                              | ToJson (button)              |                              |

- Check that all menus are populated by clicking on them and click some of their items to check they insert a formula into the selected cell.
- Check that the buttons insert their respective formulae too.