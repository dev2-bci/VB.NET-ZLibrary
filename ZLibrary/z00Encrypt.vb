Imports System
Imports System.IO
Imports System.Text
Imports System.Security.Cryptography

Public Class z00Encrypt

    Public Function Encryption(ByVal pStrPassword As String) As String
        Encryption = ""
        If pStrPassword = "" Then Exit Function

        Try
            Dim plainText As String
            Dim cipherText As String = ""

            Dim passPhrase As String
            Dim saltValue As String
            Dim hashAlgorithm As String
            Dim passwordIterations As Integer
            Dim initVector As String
            Dim keySize As Integer

            plainText = pStrPassword   ' original plaintext

            passPhrase = "Pas5pr@se"        ' can be any string
            saltValue = "s@1tValue"        ' can be any string
            hashAlgorithm = "SHA1"             ' can be "MD5"
            passwordIterations = 2                  ' can be any number
            initVector = "@1B2c3D4e5F6g7H8" ' must be 16 bytes
            keySize = 256                ' can be 192 or 128

            'Console.WriteLine(String.Format("Plaintext : {0}", plainText))

            Encryption = Encrypt(plainText, _
                                                passPhrase, _
                                                saltValue, _
                                                hashAlgorithm, _
                                                passwordIterations, _
                                                initVector, _
                                                keySize)
        Catch ex As Exception
            MsgBox("<z00Encrypt.Encryption> " & ex.Message)
        End Try
    End Function

    Public Function Decryption(ByVal pStrPassword As String) As String
        Decryption = ""
        If pStrPassword = "" Then Exit Function

        Try
            Dim plainText As String = ""
            Dim cipherText As String = ""

            Dim passPhrase As String
            Dim saltValue As String
            Dim hashAlgorithm As String
            Dim passwordIterations As Integer
            Dim initVector As String
            Dim keySize As Integer

            cipherText = pStrPassword   ' original plaintext

            passPhrase = "Pas5pr@se"        ' can be any string
            saltValue = "s@1tValue"        ' can be any string
            hashAlgorithm = "SHA1"             ' can be "MD5"
            passwordIterations = 2                  ' can be any number
            initVector = "@1B2c3D4e5F6g7H8" ' must be 16 bytes
            keySize = 256                ' can be 192 or 128

            'Console.WriteLine(String.Format("Encrypted : {0}", cipherText))

            Decryption = Decrypt(cipherText, _
                                                passPhrase, _
                                                saltValue, _
                                                hashAlgorithm, _
                                                passwordIterations, _
                                                initVector, _
                                                keySize)
        Catch ex As Exception
            MsgBox("<z00Encrypt.Decryption> " & ex.Message)
        End Try
    End Function

    ' <summary>
    ' Encrypts specified plaintext using Rijndael symmetric key algorithm
    ' and returns a base64-encoded result.
    ' </summary>
    ' <param name="plainText">
    ' Plaintext value to be encrypted.
    ' </param>
    ' <param name="passPhrase">
    ' Passphrase from which a pseudo-random password will be derived. The 
    ' derived password will be used to generate the encryption key. 
    ' Passphrase can be any string. In this example we assume that this 
    ' passphrase is an ASCII string.
    ' </param>
    ' <param name="saltValue">
    ' Salt value used along with passphrase to generate password. Salt can 
    ' be any string. In this example we assume that salt is an ASCII string.
    ' </param>
    ' <param name="hashAlgorithm">
    ' Hash algorithm used to generate password. Allowed values are: "MD5" and
    ' "SHA1". SHA1 hashes are a bit slower, but more secure than MD5 hashes.
    ' </param>
    ' <param name="passwordIterations">
    ' Number of iterations used to generate password. One or two iterations
    ' should be enough.
    ' </param>
    ' <param name="initVector">
    ' Initialization vector (or IV). This value is required to encrypt the 
    ' first block of plaintext data. For RijndaelManaged class IV must be 
    ' exactly 16 ASCII characters long.
    ' </param>
    ' <param name="keySize">
    ' Size of encryption key in bits. Allowed values are: 128, 192, and 256. 
    ' Longer keys are more secure than shorter keys.
    ' </param>
    ' <returns>
    ' Encrypted value formatted as a base64-encoded string.
    ' </returns>
    Public Function Encrypt(ByVal plainText As String, _
                                   ByVal passPhrase As String, _
                                   ByVal saltValue As String, _
                                   ByVal hashAlgorithm As String, _
                                   ByVal passwordIterations As Integer, _
                                   ByVal initVector As String, _
                                   ByVal keySize As Integer) _
                           As String

        ' Convert strings into byte arrays.
        ' Let us assume that strings only contain ASCII codes.
        ' If strings include Unicode characters, use Unicode, UTF7, or UTF8 
        ' encoding.
        Dim initVectorBytes As Byte()
        initVectorBytes = Encoding.ASCII.GetBytes(initVector)

        Dim saltValueBytes As Byte()
        saltValueBytes = Encoding.ASCII.GetBytes(saltValue)

        ' Convert our plaintext into a byte array.
        ' Let us assume that plaintext contains UTF8-encoded characters.
        Dim plainTextBytes As Byte()
        plainTextBytes = Encoding.UTF8.GetBytes(plainText)

        ' First, we must create a password, from which the key will be derived.
        ' This password will be generated from the specified passphrase and 
        ' salt value. The password will be created using the specified hash 
        ' algorithm. Password creation can be done in several iterations.


        'Dim password As PasswordDeriveBytes
        'password = New PasswordDeriveBytes(passPhrase, _
        '                                   saltValueBytes, _
        '                                   hashAlgorithm, _
        '                                   passwordIterations)

        Dim password As Rfc2898DeriveBytes
        password = New Rfc2898DeriveBytes(passPhrase, _
                                           saltValueBytes, _
                                           passwordIterations)

        ' Use the password to generate pseudo-random bytes for the encryption
        ' key. Specify the size of the key in bytes (instead of bits).
        Dim keyBytes As Byte()
        keyBytes = password.GetBytes(keySize / 8)
       
        ' Create uninitialized Rijndael encryption object.
        Dim symmetricKey As RijndaelManaged
        symmetricKey = New RijndaelManaged()

        ' It is reasonable to set encryption mode to Cipher Block Chaining
        ' (CBC). Use default options for other symmetric key parameters.
        symmetricKey.Mode = CipherMode.CBC

        ' Generate encryptor from the existing key bytes and initialization 
        ' vector. Key size will be defined based on the number of the key 
        ' bytes.
        Dim encryptor As ICryptoTransform
        encryptor = symmetricKey.CreateEncryptor(keyBytes, initVectorBytes)

        ' Define memory stream which will be used to hold encrypted data.
        Dim memoryStream As MemoryStream
        memoryStream = New MemoryStream()

        ' Define cryptographic stream (always use Write mode for encryption).
        Dim cryptoStream As CryptoStream
        cryptoStream = New CryptoStream(memoryStream, _
                                        encryptor, _
                                        CryptoStreamMode.Write)
        ' Start encrypting.
        cryptoStream.Write(plainTextBytes, 0, plainTextBytes.Length)

        ' Finish encrypting.
        cryptoStream.FlushFinalBlock()

        ' Convert our encrypted data from a memory stream into a byte array.
        Dim cipherTextBytes As Byte()
        cipherTextBytes = memoryStream.ToArray()

        ' Close both streams.
        memoryStream.Close()
        cryptoStream.Close()

        ' Convert encrypted data into a base64-encoded string.
        Dim cipherText As String
        cipherText = Convert.ToBase64String(cipherTextBytes)

        ' Return encrypted string.
        Encrypt = cipherText
    End Function

    ' <summary>
    ' Decrypts specified ciphertext using Rijndael symmetric key algorithm.
    ' </summary>
    ' <param name="cipherText">
    ' Base64-formatted ciphertext value.
    ' </param>
    ' <param name="passPhrase">
    ' Passphrase from which a pseudo-random password will be derived. The 
    ' derived password will be used to generate the encryption key. 
    ' Passphrase can be any string. In this example we assume that this 
    ' passphrase is an ASCII string.
    ' </param>
    ' <param name="saltValue">
    ' Salt value used along with passphrase to generate password. Salt can 
    ' be any string. In this example we assume that salt is an ASCII string.
    ' </param>
    ' <param name="hashAlgorithm">
    ' Hash algorithm used to generate password. Allowed values are: "MD5" and
    ' "SHA1". SHA1 hashes are a bit slower, but more secure than MD5 hashes.
    ' </param>
    ' <param name="passwordIterations">
    ' Number of iterations used to generate password. One or two iterations
    ' should be enough.
    ' </param>
    ' <param name="initVector">
    ' Initialization vector (or IV). This value is required to encrypt the 
    ' first block of plaintext data. For RijndaelManaged class IV must be 
    ' exactly 16 ASCII characters long.
    ' </param>
    ' <param name="keySize">
    ' Size of encryption key in bits. Allowed values are: 128, 192, and 256. 
    ' Longer keys are more secure than shorter keys.
    ' </param>
    ' <returns>
    ' Decrypted string value.
    ' </returns>
    ' <remarks>
    ' Most of the logic in this function is similar to the Encrypt 
    ' logic. In order for decryption to work, all parameters of this function
    ' - except cipherText value - must match the corresponding parameters of 
    ' the Encrypt function which was called to generate the 
    ' ciphertext.
    ' </remarks>
    Public Function Decrypt(ByVal cipherText As String, _
                                   ByVal passPhrase As String, _
                                   ByVal saltValue As String, _
                                   ByVal hashAlgorithm As String, _
                                   ByVal passwordIterations As Integer, _
                                   ByVal initVector As String, _
                                   ByVal keySize As Integer) _
                           As String

        ' Convert strings defining encryption key characteristics into byte
        ' arrays. Let us assume that strings only contain ASCII codes.
        ' If strings include Unicode characters, use Unicode, UTF7, or UTF8
        ' encoding.
        Dim initVectorBytes As Byte()
        initVectorBytes = Encoding.ASCII.GetBytes(initVector)

        Dim saltValueBytes As Byte()
        saltValueBytes = Encoding.ASCII.GetBytes(saltValue)

        ' Convert our ciphertext into a byte array.
        Dim cipherTextBytes As Byte()
        cipherTextBytes = Convert.FromBase64String(cipherText)

        ' First, we must create a password, from which the key will be 
        ' derived. This password will be generated from the specified 
        ' passphrase and salt value. The password will be created using
        ' the specified hash algorithm. Password creation can be done in
        ' several iterations.

        'Dim password As PasswordDeriveBytes
        'password = New PasswordDeriveBytes(passPhrase, _
        '                                   saltValueBytes, _
        '                                   hashAlgorithm, _
        '                                   passwordIterations)

        Dim password As Rfc2898DeriveBytes
        password = New Rfc2898DeriveBytes(passPhrase, _
                                           saltValueBytes, _
                                           passwordIterations)

        ' Use the password to generate pseudo-random bytes for the encryption
        ' key. Specify the size of the key in bytes (instead of bits).
        Dim keyBytes As Byte()
        keyBytes = password.GetBytes(keySize / 8)

        ' Create uninitialized Rijndael encryption object.
        Dim symmetricKey As RijndaelManaged
        symmetricKey = New RijndaelManaged()

        ' It is reasonable to set encryption mode to Cipher Block Chaining
        ' (CBC). Use default options for other symmetric key parameters.
        symmetricKey.Mode = CipherMode.CBC

        ' Generate decryptor from the existing key bytes and initialization 
        ' vector. Key size will be defined based on the number of the key 
        ' bytes.
        Dim decryptor As ICryptoTransform
        decryptor = symmetricKey.CreateDecryptor(keyBytes, initVectorBytes)

        ' Define memory stream which will be used to hold encrypted data.
        Dim memoryStream As MemoryStream
        memoryStream = New MemoryStream(cipherTextBytes)

        ' Define memory stream which will be used to hold encrypted data.
        Dim cryptoStream As CryptoStream
        cryptoStream = New CryptoStream(memoryStream, _
                                        decryptor, _
                                        CryptoStreamMode.Read)

        ' Since at this point we don't know what the size of decrypted data
        ' will be, allocate the buffer long enough to hold ciphertext;
        ' plaintext is never longer than ciphertext.
        Dim plainTextBytes As Byte()
        ReDim plainTextBytes(cipherTextBytes.Length)

        ' Start decrypting.
        Dim decryptedByteCount As Integer
        decryptedByteCount = cryptoStream.Read(plainTextBytes, _
                                               0, _
                                               plainTextBytes.Length)

        ' Close both streams.
        memoryStream.Close()
        cryptoStream.Close()

        ' Convert decrypted data into a string. 
        ' Let us assume that the original plaintext string was UTF8-encoded.
        Dim plainText As String
        plainText = Encoding.UTF8.GetString(plainTextBytes, _
                                            0, _
                                            decryptedByteCount)

        ' Return decrypted string.
        Decrypt = plainText
    End Function

    ' <summary>
    ' Generates a hash for the given plain text value and returns a
    ' base64-encoded result. 
    ' </summary>
    ' <param name="plainText">
    ' Plaintext value to be hashed. The function does not check whether
    ' this parameter is null.
    ' </param>
    ' < name="hashAlgorithm">
    ' Name of the hash algorithm. Allowed values are: "MD5", "SHA1",
    ' "SHA256", "SHA384", and "SHA512" (if any other value is specified
    ' MD5 hashing algorithm will be used). This value is case-insensitive.
    ' </param>
    ' <returns>
    ' Hash value formatted as a base64-encoded string.
    ' </returns>
    Public Function ComputeHash(ByVal plainText As String, ByVal hashAlgorithm As String) As String
        ' If salt is not specified, generate it on the fly.
        'If (saltBytes Is Nothing) Then

        '    ' Define min and max salt sizes.
        '    Dim minSaltSize As Integer
        '    Dim maxSaltSize As Integer

        '    minSaltSize = 4
        '    maxSaltSize = 8

        '    ' Generate a random number for the size of the salt.
        '    Dim random As Random
        '    random = New Random()

        '    Dim saltSize As Integer
        '    saltSize = random.Next(minSaltSize, maxSaltSize)

        '    ' Allocate a byte array, which will hold the salt.
        '    saltBytes = New Byte(saltSize - 1) {}

        '    ' Initialize a random number generator.
        '    Dim rng As RNGCryptoServiceProvider
        '    rng = New RNGCryptoServiceProvider()

        '    ' Fill the salt with cryptographically strong byte values.
        '    rng.GetNonZeroBytes(saltBytes)
        'End If

        ' Convert plain text into a byte array.
        Dim plainTextBytes As Byte()
        plainTextBytes = Encoding.UTF8.GetBytes(plainText)

        ' Because we support multiple hashing algorithms, we must define
        ' hash object as a common (abstract) base class. We will specify the
        ' actual hashing algorithm class later during object creation.
        Dim hash As HashAlgorithm

        ' Make sure hashing algorithm name is specified.
        If (hashAlgorithm Is Nothing) Then
            hashAlgorithm = ""
        End If

        ' Initialize appropriate hashing algorithm class.
        Select Case hashAlgorithm.ToUpper()
            Case "SHA1"
                hash = New SHA1Managed()
            Case "SHA256"
                hash = New SHA256Managed()
            Case "SHA384"
                hash = New SHA384Managed()
            Case "SHA512"
                hash = New SHA512Managed()
            Case Else
                hash = New MD5CryptoServiceProvider()
        End Select

        ' Compute hash value of our plain text with appended salt.
        Dim hashBytes As Byte()
        hashBytes = hash.ComputeHash(plainTextBytes)

        ' Convert result into a base64-encoded string.
        Dim hashValue As String
        hashValue = Convert.ToBase64String(hashBytes)

        ' Return the result.
        ComputeHash = hashValue
    End Function
    Public Function Encrypt(ByVal text As String, ByVal keyString As String) As String
        Dim key = Encoding.UTF8.GetBytes(keyString)
        Using aesAlg = Aes.Create()
            aesAlg.Mode = CipherMode.CBC
            Using encryptor = aesAlg.CreateEncryptor(key, aesAlg.IV)

                Using msEncrypt = New MemoryStream()

                    Using csEncrypt = New CryptoStream(msEncrypt, encryptor, CryptoStreamMode.Write)

                        Using swEncrypt = New StreamWriter(csEncrypt)
                            swEncrypt.Write(text)
                        End Using
                    End Using

                    Dim iv = aesAlg.IV
                    Dim decryptedContent = msEncrypt.ToArray()
                    Dim result = New Byte(iv.Length + decryptedContent.Length - 1) {}
                    Buffer.BlockCopy(iv, 0, result, 0, iv.Length)
                    Buffer.BlockCopy(decryptedContent, 0, result, iv.Length, decryptedContent.Length)
                    Return Convert.ToBase64String(result)
                End Using
            End Using
        End Using
    End Function

    Public Function Decrypt(ByVal cipherText As String, ByVal keyString As String) As String
        Dim fullCipher = Convert.FromBase64String(cipherText)
        Dim iv = New Byte(15) {}
        Dim cipher = New Byte(fullCipher.Length - iv.Length - 1) {}
        Buffer.BlockCopy(fullCipher, 0, iv, 0, iv.Length)
        Buffer.BlockCopy(fullCipher, iv.Length, cipher, 0, cipher.Length)
        Dim key = Encoding.UTF8.GetBytes(keyString)

        Using aesAlg = Aes.Create()
            aesAlg.Mode = CipherMode.CBC

            Using decryptor = aesAlg.CreateDecryptor(key, iv)
                Dim result As String

                Using msDecrypt = New MemoryStream(cipher)

                    Using csDecrypt = New CryptoStream(msDecrypt, decryptor, CryptoStreamMode.Read)

                        Using srDecrypt = New StreamReader(csDecrypt)
                            result = srDecrypt.ReadToEnd()
                        End Using
                    End Using
                End Using

                Return result
            End Using
        End Using
    End Function
End Class
