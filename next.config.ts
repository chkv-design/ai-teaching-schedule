import type { NextConfig } from 'next';

const nextConfig: NextConfig = {
  // exceljs is Node-only; keep it out of the client bundle and let API routes require it.
  serverExternalPackages: ['exceljs'],
};

export default nextConfig;
