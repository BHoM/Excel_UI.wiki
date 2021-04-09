## Warning

This feature is currently in development and can be found in [this PR](https://github.com/BHoM/Excel_Toolkit/pull/283). 

It is therefore not recommended to use it on critical project as its general interface is still subject to change.

## Initial setup

1. In your Visual Basic Editor, open the `Reference` dialog. You can open it in the `Tools` section of the menu as shown below: 

![image](https://user-images.githubusercontent.com/16853390/114147616-72a5d680-994b-11eb-9e8c-6b6cfa3108fc.png)

2. Click the `Browse` button and select the `Excel_UI.tlb` file from the `C:\ProgramData\BHoM\Assemblies` folder:

![image](https://user-images.githubusercontent.com/16853390/114148266-24450780-994c-11eb-9ff4-ec8cd5058e88.png)

3. Close the `Reference` dialog by clicking the `OK` button.

## Creating a BHoM Object

All BHoM objects are created through the same process: 
- Create a new `Excel_UI.Object`
- Set its type by calling its `SetType(typeName)` and giving it the full name of the type you wish to create (i.e. namespace + name)
- Set each of its properties by calling its `SetProperty(key, value)` method and giving it the name and value of that property.

If you don't set a property, it will just keep its default value.

Here's an example of creating a `Point` this way:

```vba
Dim point As New Excel_UI.Object
Call point.SetType("BH.oM.Geometry.Point")
Call point.SetProperty("X", Range("B2").Value)
Call point.SetProperty("Y", Range("C2").Value)
Call point.SetProperty("Z", Range("D2").Value)
``` 

You might be wondering why we don't just create a `Point` object instead of an `Excel_UI.Object` with its type set to `BH.oM.Geometry.Point`. The main reason is because the BHoM can only be exposed to VBA via COM and COM has a much more restrictive type support than C#. For example generics are not supported (e.g. `List<T>`).

Note that you can also create a new object by calling the `CreateObject` method of the BHoM COM server:

```vba
Dim bhom As New Excel_UI.Server
bhom.CreateObject("BH.oM.Geometry.Point")
``` 

## Creating a Collection

Creating a collection (i.e. a list of objects) is a fairly similar process to the creation of an object:
- Create a new `Excel_UI.Collection`
- For each object you want to add to the collection
   - Create the object following [the procedure above](https://github.com/BHoM/Excel_Toolkit/wiki/Using-the-BHoM-in-VBA#creating-a-bhom-object) 
   - Add it to the collection calling the collection's `Add(item)` and passing it the new object

Here's an example on how to create a collection of `Points`:

```vba
Dim data As New Excel_UI.Collection

Dim rowIndex As Integer
For rowIndex = firstRow To lastRow

    Dim point As New Excel_UI.Object
    Call point.SetType("BH.oM.Geometry.Point")
    Call point.SetProperty("X", Cells(rowIndex, colIndex).Value)
    Call point.SetProperty("Y", Cells(rowIndex, colIndex+1).Value)
    Call point.SetProperty("Z", Cells(rowIndex, colIndex+2).Value)

    Call data.Add(point)

Next
``` 

## Calling a method

You can call a BHoM method by following this procedure:
- Create all the inputs you need to provide to that method and add them to a `Collection`
- Create an instance of `Excel_UI.Server` if you don't already have one
- Call its `CallMethod` method by providing the method name (Full namespace and method name) and the `Collection` created above

Here's an example:

```vba
Dim bhom As New Excel_UI.Server

Dim vector As New Excel_UI.Object
Call vector.SetType("BH.oM.Geometry.Vector")
Call vector.SetProperty("X", 3)
Call vector.SetProperty("Y", 4)

Dim parameters As New Excel_UI.Collection
Call parameters.Add(vector)

Dim result As Variant
result = bhom.CallMethod("BH.Engine.Geometry.Query.Length", parameters)

```

## Creating an Adapter

TODO

## Push and Pull with an Adapter

TODO