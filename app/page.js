'use client';
import dynamic from 'next/dynamic';
const VizitApp = dynamic(() => import('../components/VizitApp'), { ssr: false });
export default function Page() {
  return <VizitApp />;
}
