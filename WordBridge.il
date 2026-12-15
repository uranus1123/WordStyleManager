.assembly extern mscorlib {
  .publickeytoken = (B7 7A 5C 56 19 34 E0 89)
  .ver 4:0:0:0
}
.assembly WordBridge { .ver 0:1:3:0 }
.module WordBridge.dll
.corflags 0x00000000
.vtfixup [1] int64 fromunmanaged at SLOT
.data SLOT = int64(0)

.method public static int32 DllGetClassObject(native int, native int, native int) cil managed {
  .vtentry 1:1
  .export [1] as DllGetClassObject
  .maxstack 7
  .locals init (int32 hr)
  .try {
    call class [mscorlib]System.Reflection.Assembly [mscorlib]System.Reflection.Assembly::GetExecutingAssembly()
    callvirt instance string [mscorlib]System.Reflection.Assembly::get_Location()
    call string [mscorlib]System.IO.Path::GetDirectoryName(string)
    ldstr "StyleManager.dll"
    call string [mscorlib]System.IO.Path::Combine(string,string)
    call class [mscorlib]System.Reflection.Assembly [mscorlib]System.Reflection.Assembly::LoadFrom(string)
    ldstr "StyleManager.WordFactory"
    callvirt instance class [mscorlib]System.Type [mscorlib]System.Reflection.Assembly::GetType(string)
    ldstr "GetFactory"
    callvirt instance class [mscorlib]System.Reflection.MethodInfo [mscorlib]System.Type::GetMethod(string)
    ldnull
    ldc.i4.3
    newarr [mscorlib]System.Object
    dup
    ldc.i4.0
    ldarg.0
    box [mscorlib]System.IntPtr
    stelem.ref
    dup
    ldc.i4.1
    ldarg.1
    box [mscorlib]System.IntPtr
    stelem.ref
    dup
    ldc.i4.2
    ldarg.2
    box [mscorlib]System.IntPtr
    stelem.ref
    callvirt instance object [mscorlib]System.Reflection.MethodBase::Invoke(object,object[])
    unbox.any [mscorlib]System.Int32
    stloc.0
    leave done
  } catch [mscorlib]System.Exception {
    call int32 [mscorlib]System.Runtime.InteropServices.Marshal::GetHRForException(class [mscorlib]System.Exception)
    stloc.0
    leave done
  }
  done: ldloc.0
  ret
}
