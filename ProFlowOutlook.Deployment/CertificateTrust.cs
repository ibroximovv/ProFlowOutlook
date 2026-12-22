using System.Security.Cryptography.X509Certificates;

namespace ProFlowOutlook.Deployment
{
    // VSTO add-in'ni so'roqsiz yuklashi uchun imzo sertifikati TrustedPublisher'da turishi kerak.
    public static class CertificateTrust
    {
        public static X509Certificate2 Load(string cerPath)
        {
#if NET
            return X509CertificateLoader.LoadCertificateFromFile(cerPath);
#else
            return new X509Certificate2(cerPath);        // .NET Framework'da yangi API yo'q
#endif
        }

        public static void Install(X509Certificate2 cert)
        {
            Add(StoreName.TrustedPublisher, cert);

            // Self-signed sertifikat o'zining ildizi, shuning uchun Root'ga ham kerak.
            // CA bergan sertifikatda bu kerak emas.
            if (cert.Subject == cert.Issuer)
                Add(StoreName.Root, cert);
        }

        private static void Add(StoreName name, X509Certificate2 cert)
        {
            using (var store = new X509Store(name, StoreLocation.LocalMachine))
            {
                store.Open(OpenFlags.ReadWrite);
                store.Add(cert);        // allaqachon bor bo'lsa, takror qo'shilmaydi
            }
        }
    }
}