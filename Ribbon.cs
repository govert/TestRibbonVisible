using System;
using System.Runtime.InteropServices;
using ExcelDna.Integration.CustomUI;
using Microsoft.VisualBasic;

namespace TestRibbonVisible;

[ComVisible(true)]
public class Ribbon : ExcelRibbon
{
    private const string LoggedInGroupId = "LoggedInGroup";

    private static IRibbonUI? _ribbon;
    private static string? _userName;

    public override string GetCustomUI(string ribbonId)
    {
        return """
            <customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="OnLoad">
              <ribbon>
                <tabs>
                  <tab id="TestRibbonVisibleTab" label="Ribbon Visible Test">
                    <group id="LoginGroup" label="Login">
                      <button id="LoginButton"
                              label="Login"
                              size="large"
                              imageMso="HappyFace"
                              onAction="Login" />
                    </group>
                    <group id="LoggedInGroup"
                           label="User"
                           getVisible="GetLoggedInGroupVisible">
                      <labelControl id="UserNameLabel"
                                    getLabel="GetUserNameLabel" />
                      <button id="HelloButton"
                              label="Hello"
                              size="large"
                              imageMso="HappyFace"
                              onAction="Hello" />
                    </group>
                  </tab>
                </tabs>
              </ribbon>
            </customUI>
            """;
    }

    public void OnLoad(IRibbonUI ribbon)
    {
        _ribbon = ribbon;
    }

    public void Login(IRibbonControl control)
    {
        var enteredName = Interaction.InputBox(
            "Enter a user name:",
            "Ribbon Visible Test - Login",
            _userName ?? string.Empty);

        if (string.IsNullOrWhiteSpace(enteredName))
        {
            return;
        }

        _userName = enteredName.Trim();

        // Invalidate the entire ribbon to test that getVisible is re-evaluated.
        _ribbon?.Invalidate();
    }

    public bool GetLoggedInGroupVisible(IRibbonControl control)
    {
        return !string.IsNullOrWhiteSpace(_userName);
    }

    public string GetUserNameLabel(IRibbonControl control)
    {
        return string.IsNullOrWhiteSpace(_userName)
            ? "Not logged in"
            : $"Name: {_userName}";
    }

    public void Hello(IRibbonControl control)
    {
        var name = string.IsNullOrWhiteSpace(_userName) ? "there" : _userName;
        Interaction.MsgBox($"Hello, {name}!", MsgBoxStyle.Information, "Ribbon Visible Test");
    }
}
