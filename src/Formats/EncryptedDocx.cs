using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using STATSTG = System.Runtime.InteropServices.ComTypes.STATSTG;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

namespace WordPadClone.Formats
{
    /// <summary>
    /// OOXML password protection (ECMA-376 Agile Encryption).
    /// The encrypted package is an OLE compound file; this class uses the
    /// Windows structured-storage API instead of a private CFB implementation.
    /// </summary>
    public static class EncryptedDocx
    {
        private const uint StgmRead = 0;
        private const uint StgmReadWrite = 2;
        private const uint StgmShareExclusive = 0x10;
        private const uint StgmCreate = 0x1000;
        private const uint StgmWrite = 0x00000002;

        private const int SegmentLength = 4096;

        [DllImport("ole32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
        private static extern void StgOpenStorage(string name, IStorage priority, uint mode,
            IntPtr exclude, uint reserved, out IStorage storage);

        public static bool IsEncrypted(string path)
        {
            using (FileStream input = File.OpenRead(path))
            {
                if (input.Length < 8) return false;
                byte[] header = new byte[8];
                input.Read(header, 0, 8);
                return header[0] == 0xD0 && header[1] == 0xCF && header[2] == 0x11 && header[3] == 0xE0
                    && header[4] == 0xA1 && header[5] == 0xB1 && header[6] == 0x1A && header[7] == 0xE1;
            }
        }

        public static byte[] Decrypt(string path, string password)
        {
            using (OleStorage ole = new OleStorage(path, false))
            {
                byte[] info = ole.ReadStream("EncryptionInfo");
                byte[] package = ole.ReadStream("EncryptedPackage");
                return DecryptAgile(info, package, password);
            }
        }

        public static void EncryptStandard(string path, byte[] package, string password)
        {
            byte[] template = LoadTemplate();
            string temp = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(path)),
                "MiniWord-Template-" + Guid.NewGuid().ToString("N") + ".docx");
            File.WriteAllBytes(temp, template);
            try
            {
                using (OleStorage ole = new OleStorage(temp, true, path))
                {
                    ole.DestroyStream("EncryptionInfo");
                    ole.DestroyStream("EncryptedPackage");
                    byte[] info;
                    byte[] encrypted = EncryptStandardPayload(package, password, out info);
                    ole.WriteStream("EncryptionInfo", info);
                    ole.WriteStream("EncryptedPackage", encrypted);
                    ole.Commit();
                }
            }
            finally
            {
                try { File.Delete(temp); } catch { }
            }
        }

        public static void Encrypt(string path, byte[] package, string password)
        {
            byte[] template = LoadTemplate();
            string temp = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(path)), "MiniWord-Template-" + Guid.NewGuid().ToString("N") + ".docx");
            File.WriteAllBytes(temp, template);
            try
            {
                using (OleStorage ole = new OleStorage(temp, true, path))
                {
                    ole.DestroyStream("EncryptionInfo");
                    ole.DestroyStream("EncryptedPackage");
                    byte[] info;
                    byte[] encrypted = EncryptAgile(package, password, out info);
                    ole.WriteStream("EncryptionInfo", info);
                    ole.WriteStream("EncryptedPackage", encrypted);
                    ole.Commit();
                }
            }
            finally
            {
                try { File.Delete(temp); } catch { }
            }
        }

        private static byte[] LoadTemplate()
        {
            using (Stream embedded = typeof(EncryptedDocx).Assembly.GetManifestResourceStream("MiniWord.EncryptedTemplate"))
            {
                if (embedded != null)
                {
                    using (MemoryStream copy = new MemoryStream())
                    {
                        embedded.CopyTo(copy);
                        return copy.ToArray();
                    }
                }
            }
            string path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "assets", "encrypted-template.docx");
            if (File.Exists(path)) return File.ReadAllBytes(path);
            path = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "encrypted-template.docx");
            if (File.Exists(path)) return File.ReadAllBytes(path);
            path = Path.Combine(Environment.CurrentDirectory, "assets", "encrypted-template.docx");
            if (File.Exists(path)) return File.ReadAllBytes(path);
            throw new FileNotFoundException("No se encontró la plantilla de cifrado.", path);
        }

        private static byte[] DecryptAgile(byte[] info, byte[] package, string password)
        {
            if (info.Length < 8) throw new InvalidDataException("EncryptionInfo inválido.");
            int major = BitConverter.ToUInt16(info, 0);
            int minor = BitConverter.ToUInt16(info, 2);
            if ((major == 4 || major == 3) && minor == 2)
                return DecryptStandard(info, package, password);
            if (major != 4 || minor != 4)
                throw new NotSupportedException("Cifrado no soportado (" + major + "." + minor + ").");
            string xml = Encoding.UTF8.GetString(info, 8, info.Length - 8);
            XDocument document = XDocument.Parse(xml);
            XNamespace ns = "http://schemas.microsoft.com/office/2006/encryption";
            XNamespace p = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";
            XElement keyData = document.Root.Element(ns + "keyData");
            XElement key = document.Root.Element(ns + "keyEncryptors")
                .Element(ns + "keyEncryptor").Element(p + "encryptedKey");
            if (keyData == null || key == null) throw new InvalidDataException("Descriptor Agile incompleto.");

            byte[] encryptedKeySalt = B64(key, "saltValue");
            int spin = Int(key, "spinCount");
            int keyBits = Int(key, "keyBits");
            string hashName = Attr(key, "hashAlgorithm");
            byte[] verifierInput = B64(key, "encryptedVerifierHashInput");
            byte[] verifierHash = B64(key, "encryptedVerifierHashValue");
            byte[] encryptedKeyValue = B64(key, "encryptedKeyValue");

            byte[] h = DeriveIterated(password, encryptedKeySalt, hashName, spin);
            byte[] key1 = DeriveKey(h, BlockKeyVerifierInput, hashName, keyBits);
            byte[] key2 = DeriveKey(h, BlockKeyVerifierHash, hashName, keyBits);
            byte[] key3 = DeriveKey(h, BlockKeyKeyValue, hashName, keyBits);
            byte[] actualInput = Aes(verifierInput, key1, encryptedKeySalt, false, PaddingMode.None);
            byte[] expected = Aes(verifierHash, key2, encryptedKeySalt, false, PaddingMode.None);
            byte[] actualHash = Hash(hashName, actualInput);
            if (!EqualPrefix(actualHash, expected, actualHash.Length))
                throw new CryptographicException("Contraseña incorrecta.");

            byte[] secret = Aes(encryptedKeyValue, key3, encryptedKeySalt, false, PaddingMode.None);
            byte[] keySalt = B64(keyData, "saltValue");
            string keyHashName = Attr(keyData, "hashAlgorithm");
            int keyBlock = Int(keyData, "blockSize");
            byte[] result = DecryptPackage(package, secret, keySalt, keyHashName, keyBlock);
            return result;
        }

        private static byte[] DecryptStandard(byte[] info, byte[] package, string password)
        {
            int position = 4;
            ReadUInt32(info, ref position);
            uint headerSize = ReadUInt32(info, ref position);
            int headerStart = position;
            uint flags = ReadUInt32(info, ref position);
            uint sizeExtra = ReadUInt32(info, ref position);
            uint algId = ReadUInt32(info, ref position);
            uint algIdHash = ReadUInt32(info, ref position);
            uint keySize = ReadUInt32(info, ref position);
            uint providerType = ReadUInt32(info, ref position);
            ReadUInt32(info, ref position);
            ReadUInt32(info, ref position);
            if (algId != 0x660E && algId != 0x660F && algId != 0x6610)
                throw new NotSupportedException("Standard RC4 no soportado; use un DOCX AES.");
            position = headerStart + (int)headerSize;
            uint saltSize = ReadUInt32(info, ref position);
            if (saltSize < 16 || position + 16 + 16 + 4 + 32 > info.Length)
                throw new InvalidDataException("Verificador Standard inválido.");
            byte[] salt = Slice(info, position, 16);
            position += 16;
            byte[] encryptedVerifier = Slice(info, position, 16);
            position += 16;
            ReadUInt32(info, ref position);
            byte[] encryptedHash = Slice(info, position, 32);

            byte[] key = DeriveStandardKey(password, salt, keySize);
            byte[] verifier = AesEcb(encryptedVerifier, key, false);
            byte[] expected = Hash("SHA1", verifier);
            byte[] actual = AesEcb(encryptedHash, key, false);
            if (!EqualPrefix(expected, actual, 20)) throw new CryptographicException("Contraseña incorrecta.");

            if (package.Length < 8) throw new InvalidDataException("Paquete cifrado inválido.");
            int total = BitConverter.ToInt32(package, 0);
            byte[] encrypted = new byte[package.Length - 8];
            Buffer.BlockCopy(package, 8, encrypted, 0, encrypted.Length);
            byte[] plain = AesEcb(encrypted, key, false);
            if (total < 0 || total > plain.Length) throw new InvalidDataException("Tamaño Standard inválido.");
            byte[] result = new byte[total];
            Buffer.BlockCopy(plain, 0, result, 0, total);
            return result;
        }

        private static byte[] DeriveStandardKey(string password, byte[] salt, uint keySize)
        {
            byte[] h = Hash("SHA1", salt, Encoding.Unicode.GetBytes(password ?? string.Empty));
            for (int i = 0; i < 50000; i++)
            {
                byte[] iterator = BitConverter.GetBytes(i);
                byte[] input = new byte[4 + h.Length];
                Buffer.BlockCopy(iterator, 0, input, 0, 4);
                Buffer.BlockCopy(h, 0, input, 4, h.Length);
                h = Hash("SHA1", input);
            }
            byte[] block = BitConverter.GetBytes(0);
            byte[] hfinal = Hash("SHA1", h, block);
            byte[] buf1 = new byte[64];
            for (int i = 0; i < 64; i++) buf1[i] = 0x36;
            for (int i = 0; i < hfinal.Length; i++) buf1[i] ^= hfinal[i];
            byte[] x1 = Hash("SHA1", buf1);
            byte[] buf2 = new byte[64];
            for (int i = 0; i < 64; i++) buf2[i] = 0x5C;
            for (int i = 0; i < hfinal.Length; i++) buf2[i] ^= hfinal[i];
            byte[] x2 = Hash("SHA1", buf2);
            byte[] all = new byte[x1.Length + x2.Length];
            Buffer.BlockCopy(x1, 0, all, 0, x1.Length);
            Buffer.BlockCopy(x2, 0, all, x1.Length, x2.Length);
            int count = Math.Min((int)(keySize / 8), all.Length);
            byte[] key = new byte[count];
            Buffer.BlockCopy(all, 0, key, 0, count);
            return key;
        }

        private static byte[] AesEcb(byte[] data, byte[] key, bool encrypt)
        {
            if (data.Length % 16 != 0) throw new ArgumentException("AES-ECB length " + data.Length + " key " + key.Length);
            using (AesManaged aes = new AesManaged())
            {
                aes.Mode = CipherMode.ECB;
                aes.Padding = PaddingMode.None;
                aes.Key = key;
                aes.IV = new byte[16];
                using (ICryptoTransform transform = encrypt ? aes.CreateEncryptor() : aes.CreateDecryptor())
                    return transform.TransformFinalBlock(data, 0, data.Length);
            }
        }

        private static uint ReadUInt32(byte[] data, ref int position)
        {
            if (position + 4 > data.Length) throw new InvalidDataException("EncryptionInfo truncado.");
            uint value = BitConverter.ToUInt32(data, position);
            position += 4;
            return value;
        }

        private static byte[] Slice(byte[] data, int offset, int count)
        {
            byte[] result = new byte[count];
            Buffer.BlockCopy(data, offset, result, 0, count);
            return result;
        }

        private static byte[] EncryptStandardPayload(byte[] package, string password, out byte[] info)
        {
            byte[] salt = Random(16);
            uint keySize = 128;
            byte[] key = DeriveStandardKey(password, salt, keySize);
            byte[] verifier = Random(16);
            byte[] encryptedVerifier = AesEcb(verifier, key, true);
            byte[] verifierHash = Hash("SHA1", verifier);
            byte[] paddedHash = Pad(verifierHash, 16);
            byte[] encryptedHash = AesEcb(paddedHash, key, true);

            byte[] plain = Pad(package, 16);
            byte[] encryptedPayload = AesEcb(plain, key, true);
            byte[] encrypted = new byte[8 + encryptedPayload.Length];
            Buffer.BlockCopy(BitConverter.GetBytes(package.Length), 0, encrypted, 0, 4);
            Buffer.BlockCopy(encryptedPayload, 0, encrypted, 8, encryptedPayload.Length);

            string csp = "Microsoft Enhanced RSA and AES Cryptographic Provider";
            byte[] cspBytes = Encoding.Unicode.GetBytes(csp + "\0");
            int headerSize = 32 + cspBytes.Length;
            using (MemoryStream output = new MemoryStream())
            {
                BinaryWriter writer = new BinaryWriter(output);
                writer.Write((ushort)4); writer.Write((ushort)2);
                writer.Write((uint)0x24);
                writer.Write((uint)headerSize);
                writer.Write((uint)0x24);
                writer.Write((uint)0);
                writer.Write((uint)0x660E);
                writer.Write((uint)0x8004);
                writer.Write(keySize);
                writer.Write((uint)0x18);
                writer.Write((uint)0);
                writer.Write((uint)0);
                writer.Write(cspBytes);
                writer.Write((uint)16);
                writer.Write(salt);
                writer.Write(encryptedVerifier);
                writer.Write((uint)20);
                writer.Write(encryptedHash);
                info = output.ToArray();
            }
            return encrypted;
        }

        private static byte[] EncryptAgile(byte[] package, string password, out byte[] info)
        {
            byte[] salt = Random(16);
            byte[] keySalt = Random(16);
            byte[] secret = Random(32);
            string hashName = "SHA512";
            int keyBits = 256;
            int spin = 100000;
            byte[] h = DeriveIterated(password, salt, hashName, spin);
            byte[] key1 = DeriveKey(h, BlockKeyVerifierInput, hashName, keyBits);
            byte[] key2 = DeriveKey(h, BlockKeyVerifierHash, hashName, keyBits);
            byte[] key3 = DeriveKey(h, BlockKeyKeyValue, hashName, keyBits);

            byte[] verifierInput = Random(16);
            byte[] encryptedInput = Aes(verifierInput, key1, salt, true, PaddingMode.None);
            byte[] verifierHash = Hash(hashName, verifierInput);
            byte[] encryptedVerifier = Aes(Pad(verifierHash, 16), key2, salt, true, PaddingMode.None);
            byte[] encryptedKey = Aes(secret, key3, salt, true, PaddingMode.None);
            byte[] encryptedPackage = EncryptPackage(package, secret, keySalt, hashName);

            byte[] hmacKeySalt = Random(64);
            byte[] hmac1 = Aes(hmacKeySalt, secret,
                Hash(hashName, keySalt, BlockKeyData1, 0, 16), true, PaddingMode.None);
            byte[] hmac = HMAC(hashName, hmacKeySalt, encryptedPackage);
            byte[] hmac2 = Aes(hmac, secret,
                Hash(hashName, keySalt, BlockKeyData2, 0, 16), true, PaddingMode.None);

            string xml = "<encryption xmlns=\"http://schemas.microsoft.com/office/2006/encryption\" "
                + "xmlns:p=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\">"
                + "<keyData saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" hashSize=\"64\" "
                + "cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\" "
                + "saltValue=\"" + Convert.ToBase64String(keySalt) + "\"/>"
                + "<dataIntegrity encryptedHmacKey=\"" + Convert.ToBase64String(hmac1)
                + "\" encryptedHmacValue=\"" + Convert.ToBase64String(hmac2) + "\"/>"
                + "<keyEncryptors><keyEncryptor uri=\"http://schemas.microsoft.com/office/2006/keyEncryptor/password\">"
                + "<p:encryptedKey spinCount=\"100000\" saltSize=\"16\" blockSize=\"16\" keyBits=\"256\" "
                + "hashSize=\"64\" cipherAlgorithm=\"AES\" cipherChaining=\"ChainingModeCBC\" hashAlgorithm=\"SHA512\" "
                + "saltValue=\"" + Convert.ToBase64String(salt) + "\" "
                + "encryptedVerifierHashInput=\"" + Convert.ToBase64String(encryptedInput) + "\" "
                + "encryptedVerifierHashValue=\"" + Convert.ToBase64String(encryptedVerifier) + "\" "
                + "encryptedKeyValue=\"" + Convert.ToBase64String(encryptedKey) + "\"/>"
                + "</keyEncryptor></keyEncryptors></encryption>";
            byte[] xmlBytes = Encoding.UTF8.GetBytes(xml);
            info = new byte[8 + xmlBytes.Length];
            info[0] = 4; info[1] = 0; info[2] = 4; info[3] = 0;
            info[4] = 0x40; info[5] = 0; info[6] = 0; info[7] = 0;
            Buffer.BlockCopy(xmlBytes, 0, info, 8, xmlBytes.Length);
            return encryptedPackage;
        }

        private static byte[] DecryptPackage(byte[] package, byte[] key, byte[] salt,
            string hashName, int blockSize)
        {
            if (package.Length < 8) throw new InvalidDataException("Paquete cifrado inválido.");
            long total = BitConverter.ToInt64(package, 0);
            if (total < 0 || total > 64L * 1024 * 1024) throw new InvalidDataException("Tamaño cifrado inválido.");
            using (MemoryStream output = new MemoryStream())
            {
                int offset = 8;
                int index = 0;
                long remaining = total;
                while (offset < package.Length && remaining > 0)
                {
                    int count = Math.Min(SegmentLength, package.Length - offset);
                    byte[] segment = new byte[count];
                    Buffer.BlockCopy(package, offset, segment, 0, count);
                    byte[] iv = Hash(hashName, salt, BitConverter.GetBytes(index), 0, blockSize);
                    byte[] plain = Aes(segment, key, iv, false, PaddingMode.None);
                    int write = (int)Math.Min(plain.Length, remaining);
                    output.Write(plain, 0, write);
                    remaining -= write;
                    offset += count;
                    index++;
                }
                if (remaining != 0) throw new InvalidDataException("Paquete cifrado truncado.");
                return output.ToArray();
            }
        }

        private static byte[] EncryptPackage(byte[] package, byte[] key, byte[] salt, string hashName)
        {
            using (MemoryStream output = new MemoryStream())
            {
                output.Write(BitConverter.GetBytes((long)package.Length), 0, 8);
                int offset = 0;
                int index = 0;
                while (offset < package.Length)
                {
                    int count = Math.Min(SegmentLength, package.Length - offset);
                    byte[] segment = new byte[Pad(count, 16)];
                    Buffer.BlockCopy(package, offset, segment, 0, count);
                    byte[] iv = Hash(hashName, salt, BitConverter.GetBytes(index), 0, 16);
                    byte[] encrypted = Aes(segment, key, iv, true, PaddingMode.None);
                    output.Write(encrypted, 0, encrypted.Length);
                    offset += count;
                    index++;
                }
                return output.ToArray();
            }
        }

        private static byte[] DeriveIterated(string password, byte[] salt, string hashName, int spin)
        {
            byte[] h = Hash(hashName, salt, Encoding.Unicode.GetBytes(password ?? string.Empty));
            for (int i = 0; i < spin; i++)
            {
                byte[] iterator = BitConverter.GetBytes(i);
                byte[] input = new byte[4 + h.Length];
                Buffer.BlockCopy(iterator, 0, input, 0, 4);
                Buffer.BlockCopy(h, 0, input, 4, h.Length);
                h = Hash(hashName, input);
            }
            return h;
        }

        private static byte[] DeriveKey(byte[] h, byte[] blockKey, string hashName, int bits)
        {
            byte[] full = Hash(hashName, h, blockKey);
            byte[] key = new byte[bits / 8];
            Buffer.BlockCopy(full, 0, key, 0, key.Length);
            return key;
        }

        private static byte[] Hash(string name, params byte[][] parts)
        {
            using (HashAlgorithm algorithm = CreateHash(name))
            {
                foreach (byte[] part in parts)
                    algorithm.TransformBlock(part, 0, part.Length, part, 0);
                algorithm.TransformFinalBlock(new byte[0], 0, 0);
                return algorithm.Hash;
            }
        }

        private static byte[] Hash(string name, byte[] a, byte[] b, int offset, int count)
        {
            byte[] all = new byte[a.Length + b.Length];
            Buffer.BlockCopy(a, 0, all, 0, a.Length);
            Buffer.BlockCopy(b, 0, all, a.Length, b.Length);
            byte[] hash = Hash(name, all);
            byte[] result = new byte[count];
            Buffer.BlockCopy(hash, offset, result, 0, count);
            return result;
        }

        private static HashAlgorithm CreateHash(string name)
        {
            if (string.Equals(name, "SHA1", StringComparison.OrdinalIgnoreCase)) return new SHA1Managed();
            if (string.Equals(name, "SHA256", StringComparison.OrdinalIgnoreCase)) return new SHA256Managed();
            if (string.Equals(name, "SHA384", StringComparison.OrdinalIgnoreCase)) return new SHA384Managed();
            return new SHA512Managed();
        }

        private static byte[] HMAC(string name, byte[] key, byte[] data)
        {
            using (HMAC hmac = string.Equals(name, "SHA1", StringComparison.OrdinalIgnoreCase)
                ? (HMAC)new HMACSHA1(key) : new HMACSHA512(key))
            {
                return hmac.ComputeHash(data);
            }
        }

        private static byte[] Aes(byte[] data, byte[] key, byte[] iv, bool encrypt, PaddingMode padding)
        {
            using (RijndaelManaged aes = new RijndaelManaged())
            {
                aes.KeySize = key.Length * 8;
                aes.BlockSize = 128;
                aes.Mode = CipherMode.CBC;
                aes.Padding = padding;
                using (ICryptoTransform transform = encrypt ? aes.CreateEncryptor(key, iv) : aes.CreateDecryptor(key, iv))
                    return transform.TransformFinalBlock(data, 0, data.Length);
            }
        }

        private static byte[] Pad(byte[] data, int block)
        {
            int size = data.Length;
            if (size % block != 0) size += block - (size % block);
            byte[] result = new byte[size];
            Buffer.BlockCopy(data, 0, result, 0, data.Length);
            return result;
        }

        private static int Pad(int size, int block)
        {
            return size % block == 0 ? size : size + block - (size % block);
        }

        private static bool EqualPrefix(byte[] a, byte[] b, int count)
        {
            if (a.Length < count || b.Length < count) return false;
            for (int i = 0; i < count; i++)
                if (a[i] != b[i]) return false;
            return true;
        }

        private static byte[] Random(int size)
        {
            byte[] data = new byte[size];
            using (RNGCryptoServiceProvider random = new RNGCryptoServiceProvider()) random.GetBytes(data);
            return data;
        }

        private static string Attr(XElement element, string name)
        {
            XAttribute attr = element.Attribute(name);
            return attr == null ? string.Empty : attr.Value;
        }

        private static int Int(XElement element, string name)
        {
            int value;
            return int.TryParse(Attr(element, name), out value) ? value : 0;
        }

        private static byte[] B64(XElement element, string name)
        {
            return Convert.FromBase64String(Attr(element, name));
        }

        private static readonly byte[] BlockKeyVerifierInput =
            { 0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79 };
        private static readonly byte[] BlockKeyVerifierHash =
            { 0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E };
        private static readonly byte[] BlockKeyKeyValue =
            { 0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6 };
        private static readonly byte[] BlockKeyData1 =
            { 0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6 };
        private static readonly byte[] BlockKeyData2 =
            { 0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33 };

        [ComImport, Guid("0000000b-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        private interface IStorage
        {
            void CreateStream(string name, uint mode, int reserved1, int reserved2, out IStream stream);
            void OpenStream(string name, IntPtr reserved1, uint mode, int reserved2, out IStream stream);
            void CreateStorage(string name, uint mode, int reserved1, int reserved2, out IStorage storage);
            void OpenStorage(string name, IStorage priority, uint mode, IntPtr exclude, int reserved, out IStorage storage);
            void CopyTo(IStorage other, long[] exclude, IntPtr reserved);
            void MoveElementTo(string name, IStorage destination, string newName, uint flags);
            void Commit(uint flags);
            void Revert();
            void EnumElements(int reserved1, IntPtr reserved2, int reserved3, out IntPtr enumerator);
            void DestroyElement(string name);
            void RenameElement(string oldName, string newName);
            void SetElementTimes(string name, IntPtr created, IntPtr accessed, IntPtr modified);
            void SetClass(ref Guid clsid);
            void SetStateBits(uint state, uint mask);
            void Stat(out STATSTG stat, uint flags);
        }

        private sealed class OleStorage : IDisposable
        {
            private IStorage _storage;

            public OleStorage(string path, bool writable, string copyTo = null)
            {
                if (!string.IsNullOrEmpty(copyTo))
                {
                    File.Copy(path, copyTo, true);
                    path = copyTo;
                }
                StgOpenStorage(path, null, writable ? (StgmReadWrite | StgmShareExclusive) : (StgmRead | StgmShareExclusive),
                    IntPtr.Zero, 0, out _storage);
            }

            public byte[] ReadStream(string name)
            {
                IStream stream;
                _storage.OpenStream(name, IntPtr.Zero, StgmRead | StgmShareExclusive, 0, out stream);
                try
                {
                    STATSTG stat;
                    stream.Stat(out stat, 1);
                    int size = checked((int)stat.cbSize);
                    byte[] data = new byte[size];
                    int read = 0;
                    while (read < size)
                    {
                        int part = Math.Min(8192, size - read);
                        IntPtr gotPtr = Marshal.AllocHGlobal(4);
                        try
                        {
                            byte[] chunk = new byte[part];
                            stream.Read(chunk, part, gotPtr);
                            int got = Marshal.ReadInt32(gotPtr);
                            if (got <= 0) break;
                            Buffer.BlockCopy(chunk, 0, data, read, got);
                            read += got;
                        }
                        finally { Marshal.FreeHGlobal(gotPtr); }
                    }
                    if (read != size) throw new InvalidDataException("Stream truncado: " + name);
                    return data;
                }
                finally
                {
                    Marshal.ReleaseComObject(stream);
                }
            }

            public void DestroyStream(string name)
            {
                try { _storage.DestroyElement(name); }
                catch (COMException) { }
            }

            public void WriteStream(string name, byte[] data)
            {
                IStream stream;
                _storage.CreateStream(name, StgmCreate | StgmWrite | StgmShareExclusive, 0, 0, out stream);
                try
                {
                    IntPtr writtenPtr = Marshal.AllocHGlobal(4);
                    try
                    {
                        stream.Write(data, data.Length, writtenPtr);
                        int written = Marshal.ReadInt32(writtenPtr);
                        if (written != data.Length) throw new IOException("No se pudo escribir " + name);
                    }
                    finally { Marshal.FreeHGlobal(writtenPtr); }
                    stream.Commit(0);
                }
                finally
                {
                    Marshal.ReleaseComObject(stream);
                }
            }

            public void Commit()
            {
                _storage.Commit(0);
            }

            public void Dispose()
            {
                if (_storage != null)
                {
                    Marshal.ReleaseComObject(_storage);
                    _storage = null;
                }
            }
        }
    }
}
