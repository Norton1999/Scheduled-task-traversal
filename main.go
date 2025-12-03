package main

import (
    "fmt"
    "log"

    "github.com/go-ole/go-ole"
    "github.com/go-ole/go-ole/oleutil"
)

func main() {
    ole.CoInitialize(0)
    defer ole.CoUninitialize()

    // Create TaskService
    taskServiceObj, err := oleutil.CreateObject("Schedule.Service")
    if err != nil {
        log.Fatalf("CreateObject error: %v", err)
    }
    taskService, err := taskServiceObj.QueryInterface(ole.IID_IDispatch)
    if err != nil {
        log.Fatalf("QueryInterface error: %v", err)
    }
    defer taskService.Release()

    // Connect to service
    _, err = oleutil.CallMethod(taskService, "Connect")
    if err != nil {
        log.Fatalf("Connect error: %v", err)
    }

    // Get root folder "\"
    rootFolderDisp, err := oleutil.CallMethod(taskService, "GetFolder", "\\")
    if err != nil {
        log.Fatalf("GetFolder error: %v", err)
    }
    rootFolder := rootFolderDisp.ToIDispatch()
    defer rootFolder.Release()

    enumerateFolder(rootFolder, "\\")
}

func enumerateFolder(folder *ole.IDispatch, path string) {
    // Get tasks in the folder
    tasksDisp, _ := oleutil.CallMethod(folder, "GetTasks", 1)
    tasks := tasksDisp.ToIDispatch()
    countVar, _ := oleutil.GetProperty(tasks, "Count")
    count := int(countVar.Val)

    for i := 1; i <= count; i++ {
        itemDisp, _ := oleutil.CallMethod(tasks, "Item", i)
        item := itemDisp.ToIDispatch()

        // Get registration info
        defDisp, _ := oleutil.GetProperty(item, "Definition")
        def := defDisp.ToIDispatch()

        principalDisp, _ := oleutil.GetProperty(def, "Principal")
        principal := principalDisp.ToIDispatch()

        userID, _ := oleutil.GetProperty(principal, "UserId")
        nameVar, _ := oleutil.GetProperty(item, "Name")

        // Filter SYSTEM
        if userID.ToString() == "SYSTEM" || userID.ToString() == "NT AUTHORITY\\SYSTEM" {
            fmt.Printf("SYSTEM Task: %s%s\n", path, nameVar.ToString())
        }

        principal.Release()
        def.Release()
        item.Release()
    }

    // Recurse subfolders
    subfoldersDisp, _ := oleutil.GetProperty(folder, "SubFolders")
    subfolders := subfoldersDisp.ToIDispatch()
    countVar, _ := oleutil.GetProperty(subfolders, "Count")
    count := int(countVar.Val)

    for i := 1; i <= count; i++ {
        subDisp, _ := oleutil.CallMethod(subfolders, "Item", i)
        sub := subDisp.ToIDispatch()

        nameVar, _ := oleutil.GetProperty(sub, "Name")
        newPath := path + nameVar.ToString() + "\\"

        enumerateFolder(sub, newPath)
        sub.Release()
    }
}
