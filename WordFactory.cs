using System;
using System.Runtime.InteropServices;

namespace StyleManager {
    [ComVisible(true),Guid("00000001-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IClassFactory {
        [PreserveSig] int CreateInstance(IntPtr outer,ref Guid iid,out IntPtr instance);
        [PreserveSig] int LockServer(int flag);
    }

    [ComVisible(true),ClassInterface(ClassInterfaceType.None)]
    public sealed class WordFactory:IClassFactory {
        static int Query(object value,ref Guid iid,out IntPtr result){
            IntPtr p=Marshal.GetIUnknownForObject(value);
            try{return Marshal.QueryInterface(p,ref iid,out result);}
            finally{Marshal.Release(p);}
        }
        public static int GetFactory(IntPtr clsid,IntPtr iid,IntPtr result){
            if(result==IntPtr.Zero||iid==IntPtr.Zero||clsid==IntPtr.Zero)return unchecked((int)0x80004003);
            Marshal.WriteIntPtr(result,IntPtr.Zero);
            if((Guid)Marshal.PtrToStructure(clsid,typeof(Guid))!=typeof(WordTools).GUID)
                return unchecked((int)0x80040111);
            Guid requested=(Guid)Marshal.PtrToStructure(iid,typeof(Guid));
            IntPtr factory;
            int hr=Query(new WordFactory(),ref requested,out factory);
            Marshal.WriteIntPtr(result,factory);
            return hr;
        }
        public int CreateInstance(IntPtr outer,ref Guid iid,out IntPtr instance){
            instance=IntPtr.Zero;
            if(outer!=IntPtr.Zero)return unchecked((int)0x80040110);
            try{return Query(new WordTools(),ref iid,out instance);}
            catch(Exception e){return Marshal.GetHRForException(e);}
        }
        public int LockServer(int flag){return 0;}
    }
}
