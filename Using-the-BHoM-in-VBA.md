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

## Creating an Enum

The same process applies to creating an enum:
- Create a new `Excel_UI.Enum`
- Set its type by calling its `SetType(typeName)` and giving it the full name of the type you wish to create (i.e. namespace + name)
- Set its value by calling its `SetValue(value)` method and giving it a string that matches one of the possible values of that enum.

Here's an example in VBA:

```vba
Dim frequency As New Excel_UI.Enum
Call frequency.SetType("BH.oM.Acoustic.Frequency")
Call frequency.SetValue("Hz250")
```

Same as before, you can also create an Enum through the Server:

```vba
Dim bhom As New Excel_UI.Server
Dim frequency As New Excel_UI.Enum
Set frequency = bhom.CreateEnum("BH.oM.Acoustic.Frequency", "Hz500")
```

Finally, not that you don't have to create an enum if you just need to assign it as a property of another object. In that case you can just use a string instead:

```vba
Dim obj As New Excel_UI.Object
Call obj.SetType("BH.oM.Acoustic.Rasti")
Call obj.SetProperty("Frequency", "BH.oM.Acoustic.Frequency.Hz125")
```

## Getting a BHoM object from a cell

If a spreadsheet already contains BHoM objects, you can access those objects using the `GetObject` method from the BHoM server. 

Here's an example for both collecting an `Object` and a `Collection`:

```vba
Dim bhom As New Excel_UI.Server
    
Dim obj As Excel_UI.Object
Set obj = bhom.GetObject(Range("D1").Value)
    
Dim col As Excel_UI.Collection
Set col = bhom.GetObject(Range("D4").Value)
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

Creating an adapter works in a similar way to calling a method:
- Create all the inputs you need to provide to the constructor of that adapter and add them to a `Collection`
- Create an instance of `Excel_UI.Server` if you don't already have one
- Call its `CreateAdapter` method by providing the adapter name (Full namespace and adapter name) and the `Collection` created above

Let's say we want to create a FileAdapter. Its component's interface in Grasshopper looks like this:

![image](https://user-images.githubusercontent.com/16853390/114254338-49d02080-99e1-11eb-80f9-6d02018364e1.png)

So the code to create it in VBA will look something like this:

```vba
Dim bhom As New Excel_UI.Server
    
Dim adapterParams As New Excel_UI.Collection
adapterParams.Add(fileName)
    
Dim adapter As Excel_UI.adapter
Set adapter = bhom.CreateAdapter("BH.Adapter.File.FileAdapter", adapterParams)
```

## Push data with an Adapter

#### Basic push
Let's start with a simple Push without any configuration. The procedure is then fairly simple:
- Create the objects you want to push and add them to a `Collection`
- Create the adapter as it was done in the last section
- Push the objects calling the `Push` method of the adapter

Here's an example using the `FileAdapter` created above:

```vba
Dim dataset As New Excel_UI.Object
Set dataset = ReadDataset()  'Dataset created in a separate function

Dim objects As New Excel_UI.Collection
Call objects.Add(dataset)
    
Dim adapter As Excel_UI.adapter
Set adapter = CreateAdapter(fileName)  'Adapter created in a separate function
Call adapter.Push(objects)
```

#### Push with push type and push config

If you need more control over the way your data is pushed, you can use the optional parameters for `PushType` and `actionConfig`. `PushType`is an enum. Its possible values will be provided by intellisense when you write the call to the `Push` method so don't worry about it too much for now 😄. If you need more informations about the adapter actions in general, you can check [this part of the wiki](https://github.com/BHoM/documentation/wiki/Adapter-Actions).

Here's the same example as above but with `PushType` and `actionConfig` provided as inputs:

```vba
Dim dataset As New Excel_UI.Object
Set dataset = ReadDataset()  'Dataset created in a separate function

Dim objects As New Excel_UI.Collection
Call objects.Add(dataset)
    
Dim pushConfig As New Excel_UI.Object
Call pushConfig.SetType("BH.oM.Adapters.File.PushConfig")
Call pushConfig.SetProperty("UseDatasetSerialization", True)
Call pushConfig.SetProperty("BeautifyJson", False)
    
Dim adapter As Excel_UI.adapter
Set adapter = CreateAdapter(fileName)  'Adapter created in a separate function
Call adapter.Push(objects, "", PushType_AdapterDefault, pushConfig)
```

## Pull

#### Basic pull

The pull is very similar to a push int the way it operates:
- Create the adapter 
- Pull the objects calling the `Pull` method of the adapter and store them in a `Collection`

Here's an example for the file adapter used above:

```vba
Dim adapter As Excel_UI.adapter
Set adapter = CreateAdapter(fileName)  'Adapter created in a separate function

Dim result As Excel_UI.Collection
Set result = adapter.Pull()
```

#### Pull with a request and/or a pull config

Similarly to the `Push`, you can provide optional inputs to the `Pull` method to better control the way the `Pull` is done.

Here's an example using the SQL adapter with a request to collect data from a specific table:

```vba
Dim adapter As Excel_UI.adapter
Set adapter = CreateAdapter() 'Adapter created in a separate function

Dim request As New Excel_UI.Object
Call request.SetType("BH.oM.Adapters.SQL.TableRequest")
Call request.SetProperty("Table", tableName)

Dim result As Excel_UI.Collection
Set result = adapter.Pull(request)
```