using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using TYPEATTR = System.Runtime.InteropServices.ComTypes.TYPEATTR;
using TYPEKIND = System.Runtime.InteropServices.ComTypes.TYPEKIND;
using VARDESC = System.Runtime.InteropServices.ComTypes.VARDESC;
using VARKIND = System.Runtime.InteropServices.ComTypes.VARKIND;

namespace WinCCGrafexe
{
    [ComImport]
    [Guid("00020400-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IDispatchTypeInfo
    {
        [PreserveSig]
        int GetTypeInfoCount(out uint count);

        void GetTypeInfo(uint index, uint locale, out ITypeInfo info);
    }

    public static class TypeLibraryReader
    {
        public static Dictionary<string, int> ReadConstants(object instance, string[] names)
        {
            if (instance == null || names == null || names.Length == 0)
                throw new ArgumentException("An attached COM instance and constant names are required.");

            var requested = new HashSet<string>(names, StringComparer.Ordinal);
            var result = new Dictionary<string, int>(StringComparer.Ordinal);
            ITypeInfo instanceInfo = null;
            ITypeLib library = null;
            try
            {
                var dispatch = (IDispatchTypeInfo)instance;
                uint count;
                Marshal.ThrowExceptionForHR(dispatch.GetTypeInfoCount(out count));
                if (count == 0)
                    throw new InvalidOperationException("Graphics Designer exposes no dispatch type information.");

                dispatch.GetTypeInfo(0, 0, out instanceInfo);
                int libraryIndex;
                instanceInfo.GetContainingTypeLib(out library, out libraryIndex);
                for (int index = 0; index < library.GetTypeInfoCount(); index++)
                {
                    ITypeInfo info = null;
                    IntPtr attributePointer = IntPtr.Zero;
                    try
                    {
                        library.GetTypeInfo(index, out info);
                        info.GetTypeAttr(out attributePointer);
                        var attributes = (TYPEATTR)Marshal.PtrToStructure(attributePointer, typeof(TYPEATTR));
                        if (attributes.typekind != TYPEKIND.TKIND_ENUM)
                            continue;

                        for (int variableIndex = 0; variableIndex < attributes.cVars; variableIndex++)
                        {
                            IntPtr descriptorPointer = IntPtr.Zero;
                            try
                            {
                                info.GetVarDesc(variableIndex, out descriptorPointer);
                                var descriptor = (VARDESC)Marshal.PtrToStructure(descriptorPointer, typeof(VARDESC));
                                if (descriptor.varkind != VARKIND.VAR_CONST)
                                    continue;

                                string name, documentation, helpFile;
                                int helpContext;
                                info.GetDocumentation(descriptor.memid, out name, out documentation, out helpContext, out helpFile);
                                if (!requested.Contains(name))
                                    continue;

                                int value = Convert.ToInt32(
                                    Marshal.GetObjectForNativeVariant(descriptor.desc.lpvarValue),
                                    CultureInfo.InvariantCulture);
                                int previous;
                                if (result.TryGetValue(name, out previous) && previous != value)
                                    throw new InvalidOperationException("Conflicting type-library values for " + name);
                                result[name] = value;
                            }
                            finally
                            {
                                if (descriptorPointer != IntPtr.Zero)
                                    info.ReleaseVarDesc(descriptorPointer);
                            }
                        }
                    }
                    finally
                    {
                        if (attributePointer != IntPtr.Zero)
                            info.ReleaseTypeAttr(attributePointer);
                        Release(info);
                    }
                }

                foreach (string name in requested)
                    if (!result.ContainsKey(name))
                        throw new InvalidOperationException("Required Graphics Designer enum is missing: " + name);
                return result;
            }
            finally
            {
                Release(library);
                Release(instanceInfo);
            }
        }

        private static void Release(object value)
        {
            if (value != null && Marshal.IsComObject(value))
                Marshal.ReleaseComObject(value);
        }
    }
}
