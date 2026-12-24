param([string]$Dll)
$ErrorActionPreference = 'Stop'
Add-Type @"
using System;
using System.Runtime.InteropServices;
public static class ComSmoke {
  [DllImport("oleaut32")] static extern IntPtr SafeArrayCreateVector(ushort vt, int lower, uint count);
  [DllImport("oleaut32")] static extern int SafeArrayDestroy(IntPtr array);
  [UnmanagedFunctionPointer(CallingConvention.StdCall)]
  delegate int Connect(IntPtr self, IntPtr app, int mode, IntPtr addin, ref IntPtr custom);
  [UnmanagedFunctionPointer(CallingConvention.StdCall)]
  delegate int Event(IntPtr self, ref IntPtr custom);
  [UnmanagedFunctionPointer(CallingConvention.StdCall)]
  delegate int Disconnect(IntPtr self, int mode, ref IntPtr custom);
  static T Method<T>(IntPtr ptr, int slot) {
    var function = Marshal.ReadIntPtr(Marshal.ReadIntPtr(ptr), slot * IntPtr.Size);
    return (T)(object)Marshal.GetDelegateForFunctionPointer(function, typeof(T));
  }
  public static void Verify(object instance, Type lifetime) {
    IntPtr connection = Marshal.GetComInterfaceForObject(instance, lifetime);
    IntPtr tray = SafeArrayCreateVector(12, 0, 1);
    try {
      Marshal.ThrowExceptionForHR(Method<Connect>(connection, 7)(connection, IntPtr.Zero, 1, IntPtr.Zero, ref tray));
      Marshal.ThrowExceptionForHR(Method<Event>(connection, 9)(connection, ref tray));
      Marshal.ThrowExceptionForHR(Method<Event>(connection, 10)(connection, ref tray));
      Marshal.ThrowExceptionForHR(Method<Event>(connection, 11)(connection, ref tray));
      Marshal.ThrowExceptionForHR(Method<Disconnect>(connection, 8)(connection, 0, ref tray));
    } finally { SafeArrayDestroy(tray); Marshal.Release(connection); }
  }
}
"@
$a = [Reflection.Assembly]::LoadFrom($Dll)
[ComSmoke]::Verify($a.CreateInstance('FontDock.Connect'), $a.GetType('FontDock.IDTExtensibility2'))
'PASS: native COM lifecycle slots with a real SAFEARRAY(VARIANT)'
