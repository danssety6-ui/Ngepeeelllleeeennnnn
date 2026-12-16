







import React, { useState, useEffect, useCallback, useMemo, useRef } from 'react';
import { motion } from 'motion/react';
import firebase from 'firebase/compat/app';
// FIX: Removed v9 firestore imports that were causing errors. The v8-style `db` object from firebase.ts will be used instead.
import { auth, db } from './services/firebase';
import { CUSTOMERS, MONTHS, API_SECRET_CODE } from './constants';
import type { BillingData, Customer, LockStates, BillingRecord } from './types';
import { 
    calculateAndFormatTotal, 
    getBankAdminFee,
    roundBasedOnRule, 
    exportToExcel, 
    exportToPdf 
} from './services/utils';

// Type alias for Firebase User
type User = firebase.User;

// Type declarations for window-loaded libraries
declare var XLSX: any;
declare var jspdf: any;

// --- Helper & UI Components ---

const Spinner: React.FC = () => (
    <div className="flex justify-center items-center h-screen w-screen fixed top-0 left-0 bg-white bg-opacity-75 z-50">
        <div className="animate-spin rounded-full h-16 w-16 border-t-4 border-b-4 border-blue-500"></div>
    </div>
);

const Toast: React.FC<{ message: string; show: boolean; isError?: boolean; onClose: () => void; }> = ({ message, show, isError, onClose }) => {
    useEffect(() => {
        if (show) {
            const timer = setTimeout(() => {
                onClose();
            }, 3000);
            return () => clearTimeout(timer);
        }
    }, [show, onClose]);

    if (!show) return null;

    return (
        <div className={`fixed bottom-5 right-5 p-4 rounded-lg text-white shadow-xl transition-opacity duration-300 ${isError ? 'bg-red-500' : 'bg-green-600'} ${show ? 'opacity-100' : 'opacity-0'}`}>
            <div className="flex justify-between items-center">
                <span>{message}</span>
                <button onClick={onClose} className="ml-4 text-xl font-bold">&times;</button>
            </div>
        </div>
    );
};

const LockIcon: React.FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor">
        <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 15v2m-6 4h12a2 2 0 002-2v-6a2 2 0 00-2-2H6a2 2 0 00-2 2v6a2 2 0 002 2zm10-10V7a4 4 0 00-8 0v4h8z" />
    </svg>
);

const UnlockIcon: React.FC<{ className?: string }> = ({ className }) => (
    <svg xmlns="http://www.w3.org/2000/svg" className={className} fill="none" viewBox="0 0 24 24" stroke="currentColor">
        <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 15v2m-6 4h12a2 2 0 002-2v-6a2 2 0 00-2-2H6a2 2 0 00-2 2v6a2 2 0 002 2zm10-10V7a4 4 0 00-8 0v4h8zM15 9H9" />
    </svg>
);

// --- Modals ---

interface ModalProps {
    show: boolean;
    onClose: () => void;
    title: string;
    children: React.ReactNode;
    footer: React.ReactNode;
}
const Modal: React.FC<ModalProps> = ({ show, onClose, title, children, footer }) => {
    if (!show) return null;
    return (
        <div className="fixed inset-0 bg-black bg-opacity-50 z-40 flex justify-center items-center">
            <div className="bg-white rounded-lg shadow-xl w-full max-w-md m-4">
                <div className="flex justify-between items-center p-4 border-b">
                    <h5 className="text-xl font-bold">{title}</h5>
                    <button onClick={onClose} className="text-black text-2xl">&times;</button>
                </div>
                <div className="p-4">{children}</div>
                <div className="flex justify-end p-4 border-t gap-2">{footer}</div>
            </div>
        </div>
    );
};

// --- App Pages & Major Components ---

const LoginPage: React.FC = () => {
    const [username, setUsername] = useState('');
    const [password, setPassword] = useState('');
    const [error, setError] = useState('');
    const [loading, setLoading] = useState(false);

    const handleLogin = async (e: React.FormEvent) => {
        e.preventDefault();
        const cleanedUsername = username.trim();
        if (!cleanedUsername || !password) {
            setError('Username dan password harus diisi.');
            return;
        }
        setLoading(true);
        setError('');
        const email = cleanedUsername.includes('@') ? cleanedUsername : `${cleanedUsername}@km.com`;

        try {
            await auth.signInWithEmailAndPassword(email, password);
        } catch (error: any) {
            console.error('Login error:', error);
            const code = error?.code || '';

            // Fallback jika browser memblokir IndexedDB / LocalStorage (mode privat / WebView)
            if (code === 'auth/web-storage-unsupported' || code === 'auth/internal-error') {
                try {
                    await auth.setPersistence(firebase.auth.Auth.Persistence.SESSION);
                    await auth.signInWithEmailAndPassword(email, password);
                    return;
                } catch (retryError: any) {
                    console.error('Login retry error:', retryError);
                    error = retryError;
                }
            }

            const finalCode = error?.code || '';
            let message = `Terjadi kesalahan saat login${finalCode ? ` (${finalCode})` : ''}.`;

            if (
                finalCode === 'auth/wrong-password' ||
                finalCode === 'auth/user-not-found' ||
                finalCode === 'auth/invalid-credential' ||
                finalCode === 'auth/invalid-login-credentials'
            ) {
                message = 'Username atau password salah.';
            } else if (finalCode === 'auth/invalid-email') {
                message = 'Format username tidak valid. Pastikan tidak ada spasi atau karakter khusus.';
            } else if (finalCode === 'auth/too-many-requests') {
                message = 'Terlalu banyak percobaan login gagal. Silakan tunggu beberapa menit lalu coba lagi.';
            } else if (finalCode === 'auth/network-request-failed') {
                message = 'Gagal terhubung ke server login. Periksa koneksi internet atau matikan pemblokir iklan/VPN.';
            } else if (finalCode === 'auth/user-disabled') {
                message = 'Akun ini telah dinonaktifkan oleh administrator.';
            } else if (finalCode === 'auth/unauthorized-domain') {
                message = 'Domain situs ini belum terdaftar di Firebase Console (Authentication → Authorized Domains).';
            } else if (error?.message) {
                message = `Terjadi kesalahan (${finalCode || 'error'}): ${error.message}`;
            }

            setError(message);
        } finally {
            setLoading(false);
        }
    };

    return (
        <div className="min-h-screen flex items-center justify-center bg-sky-100 p-4">
            <div className="w-full max-w-sm">
                <div className="bg-white rounded-2xl shadow-2xl p-6 md:p-8 transition-transform transform hover:-translate-y-2">
                    <div className="text-center mb-6">
                        <svg xmlns="http://www.w3.org/2000/svg" width="64" height="64" fill="currentColor" className="bi bi-shield-lock-fill text-blue-500 mx-auto" viewBox="0 0 16 16">
                            <path fillRule="evenodd" d="M8 0c-.084 0-.168.003-.25.007l.004-.007C3.414.128 0 3.558 0 8s3.414 7.872 7.75 7.993l.25.007.25-.007C12.586 15.872 16 12.442 16 8s-3.414-7.872-7.75-7.993l-.25-.007-.25.007A4.964 4.964 0 0 0 8 0zm0 5a1.5 1.5 0 0 1 .5 2.915l.385 1.99a.5.5 0 0 1-.491.595h-.788a.5.5 0 0 1-.49-.595l.384-1.99A1.5 1.5 0 0 1 8 5z"/>
                        </svg>
                        <h2 className="card-title text-center font-bold text-2xl mt-4">Login</h2>
                    </div>
                    {error && <div className="bg-red-100 border border-red-400 text-red-700 px-4 py-3 rounded relative mb-4 text-sm break-words" role="alert">{error}</div>}
                    <form onSubmit={handleLogin}>
                        <div className="mb-4">
                            <label htmlFor="usernameInput" className="block text-gray-700 text-sm font-bold mb-2">Username</label>
                            <div className="flex">
                                <input type="text" id="usernameInput" value={username} onChange={e => setUsername(e.target.value)} autoCapitalize="none" autoCorrect="off" spellCheck={false} className="shadow appearance-none border rounded-l-md w-full py-2 px-3 text-gray-700 leading-tight focus:outline-none focus:ring-2 focus:ring-blue-500" placeholder="Username" required />
                                <span className="inline-flex items-center px-3 rounded-r-md border border-l-0 border-gray-300 bg-gray-50 text-gray-500 text-sm">@km.com</span>
                            </div>
                        </div>
                        <div className="mb-6">
                            <label htmlFor="passwordInput" className="block text-gray-700 text-sm font-bold mb-2">Password</label>
                            <input type="password" id="passwordInput" value={password} onChange={e => setPassword(e.target.value)} className="shadow appearance-none border rounded w-full py-2 px-3 text-gray-700 mb-3 leading-tight focus:outline-none focus:ring-2 focus:ring-blue-500" required />
                        </div>
                        <div className="flex items-center justify-between">
                            <button className="bg-blue-500 hover:bg-blue-700 text-white font-bold py-3 px-4 rounded-lg focus:outline-none focus:shadow-outline w-full disabled:bg-blue-300" type="submit" disabled={loading}>
                                {loading ? <span className="animate-spin inline-block w-5 h-5 border-2 border-white border-t-transparent rounded-full"></span> : 'Login'}
                            </button>
                        </div>
                    </form>
                </div>
            </div>
        </div>
    );
};

const MainApp: React.FC<{ user: User }> = ({ user }) => {
    const [selectedYear, setSelectedYear] = useState<string>(new Date().getFullYear().toString());
    const [selectedMonth, setSelectedMonth] = useState<string>(MONTHS[new Date().getMonth()]);
    const [billingData, setBillingData] = useState<BillingData>({});
    const [isLoading, setIsLoading] = useState(true);
    
    const [toast, setToast] = useState({ show: false, message: '', isError: false });
    
    // Modals state
    const [showConfirmationModal, setShowConfirmationModal] = useState(false);
    const [confirmationInput, setConfirmationInput] = useState('');
    const [confirmationError, setConfirmationError] = useState(false);
    const [unlockAction, setUnlockAction] = useState<'bill' | 'month' | null>(null);

    const [showApiCodeModal, setShowApiCodeModal] = useState(false);
    const [apiCodeInput, setApiCodeInput] = useState('');
    const [apiCodeError, setApiCodeError] = useState(false);
    const [apiVersion, setApiVersion] = useState<'v1' | 'v2'>('v2');

    const [showProgressModal, setShowProgressModal] = useState(false);
    const [progress, setProgress] = useState({ percent: 0, status: '', log: '', failed: [] as Customer[] });
    const [isFetchingApi, setIsFetchingApi] = useState(false);
    const [isPausedApi, setIsPausedApi] = useState(false);
    const [pauseReason, setPauseReason] = useState<string>('');
    const [remainingCustomers, setRemainingCustomers] = useState<Customer[]>([]);
    const [pausedApiVersion, setPausedApiVersion] = useState<'v1' | 'v2'>('v2');
    const stopFetchRef = useRef(false);
    const fetchAbortControllerRef = useRef<AbortController | null>(null);
    const sleepTimerRef = useRef<ReturnType<typeof setTimeout> | null>(null);
    const sleepResolveRef = useRef<(() => void) | null>(null);

    // My IP state
    const [showIpModal, setShowIpModal] = useState(false);
    const [deviceIp, setDeviceIp] = useState<string>('Memuat...');
    const [serverIp, setServerIp] = useState<string>('Memuat...');
    const [isIpLoading, setIsIpLoading] = useState(false);
    const [copiedKey, setCopiedKey] = useState<string | null>(null);

    const [officerName, setOfficerName] = useState<string>('');
    const [showOfficerModal, setShowOfficerModal] = useState(false);
    const [officerInput, setOfficerInput] = useState('');
    const [officerError, setOfficerError] = useState(false);
    const [showOfficerManageModal, setShowOfficerManageModal] = useState(false);
    const [newOfficerName, setNewOfficerName] = useState('');

    // View state
    const [isMobileTableView, setIsMobileTableView] = useState(false);
    const [mobileSearch, setMobileSearch] = useState('');
    const [rtFilter, setRtFilter] = useState<'All' | '05' | '06'>('All');
    
    const showToast = (message: string, isError = false) => {
        setToast({ show: true, message, isError });
    };

    const fetchMyIp = async () => {
        setIsIpLoading(true);
        setDeviceIp('Mendeteksi...');
        setServerIp('Mendeteksi...');

        // 1. Fetch IP Perangkat langsung dari browser (CORS enabled)
        try {
            const res = await fetch('https://api64.ipify.org?format=json', { cache: 'no-store' });
            if (res.ok) {
                const data = await res.json();
                if (data.ip) setDeviceIp(data.ip);
            } else {
                throw new Error('Fallback IPv4');
            }
        } catch {
            try {
                const res4 = await fetch('https://api.ipify.org?format=json', { cache: 'no-store' });
                if (res4.ok) {
                    const data4 = await res4.json();
                    if (data4.ip) setDeviceIp(data4.ip);
                } else {
                    setDeviceIp('Tidak dapat mendeteksi IP');
                }
            } catch {
                setDeviceIp('Tidak dapat mendeteksi IP');
            }
        }

        // 2. Fetch IP Server dari backend Express / Netlify Functions (jika berjalan)
        try {
            const sRes = await fetch('/api/my-ip', { cache: 'no-store' });
            const contentType = sRes.headers.get('content-type') || '';
            if (sRes.ok && contentType.includes('application/json')) {
                const sData = await sRes.json();
                if (sData.serverIp) {
                    setServerIp(sData.serverIp);
                } else {
                    setServerIp('Hosting Statis (Netlify)');
                }
            } else {
                setServerIp('Hosting Statis (Netlify)');
            }
        } catch {
            setServerIp('Hosting Statis (Netlify)');
        } finally {
            setIsIpLoading(false);
        }
    };

    const handleCopyIp = (text: string, key: string) => {
        if (!text || text.includes('Memuat') || text.includes('Mendeteksi') || text.includes('Tidak dapat')) return;
        navigator.clipboard.writeText(text).then(() => {
            setCopiedKey(key);
            showToast(`IP ${text} berhasil disalin!`);
            setTimeout(() => setCopiedKey(null), 2500);
        }).catch(() => {
            showToast("Gagal menyalin otomatis, silakan salin manual.", true);
        });
    };

    const debouncedSave = useCallback(
        // FIX: Switched to v8 `set` method on the document reference.
        debounce((newData: BillingData, dbRef: any) => {
            dbRef.set({ data: newData })
                .then(() => showToast("Perubahan berhasil disimpan."))
                .catch((error: any) => {
                    console.error("Error saving data: ", error);
                    showToast("Gagal menyimpan data ke server.", true);
                });
        }, 1500),
        []
    );

    useEffect(() => {
        setIsLoading(true);
        const docId = `billing_${selectedYear}`;
        // FIX: Switched to v8 method for creating a document reference.
        const dbRef = db.collection('users').doc(user.uid).collection('data').doc(docId);

        // FIX: Switched to v8 `onSnapshot` method from the document reference.
        const unsubscribe = dbRef.onSnapshot((docSnap) => {
            const data = (docSnap.exists && docSnap.data()?.data) || {};
            if (!data['--locks--']) {
                data['--locks--'] = {};
                MONTHS.forEach(m => {
                    data['--locks--'][m] = { billLocked: false, monthFinalized: false };
                });
            }
            setBillingData(data);
            setIsLoading(false);

            // Sync to express server cache so payment.html works
            fetch('/api/sync-billing-data', {
                method: 'POST',
                headers: { 'Content-Type': 'application/json' },
                body: JSON.stringify({ billingData: data, year: selectedYear })
            }).catch(err => console.warn("Notice syncing billing data:", err?.message || err));

            // Sync to public firestore document if permissions allow
            db.collection('public_shared').doc(`billing_${selectedYear}`).set({
                data: data,
                updatedAt: firebase.firestore.FieldValue.serverTimestamp()
            }).catch(err => {
                // Ignore permission error if public_shared is restricted by security rules
                if (err?.code !== 'permission-denied') {
                    console.warn("Public firestore sync not available:", err?.message || err);
                }
            });
        }, (error) => {
            console.error("Error listening to data: ", error);
            showToast("Gagal memuat data real-time.", true);
            setIsLoading(false);
        });

        return () => unsubscribe();
    }, [user, selectedYear, debouncedSave]);

    useEffect(() => {
        if (!isFetchingApi) {
            setIsPausedApi(false);
            setPauseReason('');
            setRemainingCustomers([]);
        }
    }, [selectedMonth, selectedYear]);

    useEffect(() => {
        if (user) {
            setShowOfficerModal(true);
        }
    }, [user]);

    const handleDataChange = (customerId: string, field: string, value: string | number | boolean) => {
        if (field === 'paid' && value === true) {
            showToast("Menyimpan status pembayaran ke database...");
        }

        setBillingData(prevData => {
            const newData = JSON.parse(JSON.stringify(prevData));
            if (!newData[customerId]) newData[customerId] = {};
            if (!newData[customerId][selectedMonth]) newData[customerId][selectedMonth] = {};
            
            newData[customerId][selectedMonth][field] = value;

            // Record officer name when paid is checked, remove it when unchecked
            if (field === 'paid') {
                if (value === true) {
                    newData[customerId][selectedMonth].officer = officerName;
                } else {
                    delete newData[customerId][selectedMonth].officer;
                }
            }
            
            const docId = `billing_${selectedYear}`;
            // FIX: Switched to v8 method for creating a document reference.
            const dbRef = db.collection('users').doc(user.uid).collection('data').doc(docId);
            debouncedSave(newData, dbRef);
            
            return newData;
        });
    };

    // FIX: Dedicated function to handle lock state changes to avoid type conflicts.
    const handleLockDataChange = (month: string, value: LockStates) => {
        setBillingData(prevData => {
            const newData = JSON.parse(JSON.stringify(prevData));
            if (!newData['--locks--']) {
                newData['--locks--'] = {};
            }
            // FIX: Removed unnecessary type cast due to improved BillingData type.
            newData['--locks--'][month] = value;

            const docId = `billing_${selectedYear}`;
            // FIX: Switched to v8 method for creating a document reference.
            const dbRef = db.collection('users').doc(user.uid).collection('data').doc(docId);
            debouncedSave(newData, dbRef);

            return newData;
        });
    };

    const handleOfficersListChange = (newOfficers: string[]) => {
        setBillingData(prevData => {
            const newData = JSON.parse(JSON.stringify(prevData));
            newData['--officers--'] = newOfficers;
            
            const docId = `billing_${selectedYear}`;
            const dbRef = db.collection('users').doc(user.uid).collection('data').doc(docId);
            debouncedSave(newData, dbRef);
            return newData;
        });
    };

    const handleImportExcel = (e: React.ChangeEvent<HTMLInputElement>) => {
        const file = e.target.files?.[0];
        if (!file) return;
        
        const reader = new FileReader();
        reader.onload = (event) => {
            try {
                const data = new Uint8Array(event.target!.result as ArrayBuffer);
                const workbook = XLSX.read(data, { type: 'array' });
                const json = XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]]);

                if (json.length === 0) throw new Error('File Excel kosong.');

                const headers = Object.keys(json[0] as any);
                if (!['ID Pelanggan', 'Tagihan Pokok (Rp)'].every(h => headers.includes(h))) {
                    throw new Error('Format file Excel tidak sesuai.');
                }
                
                let recordsUpdated = 0;
                setBillingData(prevData => {
                    const newData = JSON.parse(JSON.stringify(prevData));
                    (json as any[]).forEach(row => {
                        const customerId = String(row['ID Pelanggan']);
                        const bill = row['Tagihan Pokok (Rp)'];

                        if (CUSTOMERS.some(c => c.id === customerId) && bill !== undefined && bill !== null) {
                            if (!newData[customerId]) newData[customerId] = {};
                            if (!newData[customerId][selectedMonth]) newData[customerId][selectedMonth] = {};
                            newData[customerId][selectedMonth].bill = bill;
                            recordsUpdated++;
                        }
                    });

                    const docId = `billing_${selectedYear}`;
                    // FIX: Switched to v8 method for creating a document reference and saving data.
                    const dbRef = db.collection('users').doc(user.uid).collection('data').doc(docId);
                    dbRef.set({ data: newData }); // Save immediately
                    
                    return newData;
                });
                showToast(`${recordsUpdated} data berhasil diimpor.`);
            } catch (error: any) {
                showToast(`Gagal memproses file: ${error.message}`, true);
            } finally {
                e.target.value = '';
            }
        };
        reader.readAsArrayBuffer(file);
    };

    const interruptibleSleep = (ms: number) => {
        return new Promise<void>(resolve => {
            sleepResolveRef.current = resolve;
            sleepTimerRef.current = setTimeout(() => {
                sleepTimerRef.current = null;
                sleepResolveRef.current = null;
                resolve();
            }, ms);
        });
    };

    const handleStopApiFetch = () => {
        if (!isFetchingApi) return;
        stopFetchRef.current = true;
        if (fetchAbortControllerRef.current) {
            fetchAbortControllerRef.current.abort();
        }
        if (sleepTimerRef.current) {
            clearTimeout(sleepTimerRef.current);
            sleepTimerRef.current = null;
        }
        if (sleepResolveRef.current) {
            const resolve = sleepResolveRef.current;
            sleepResolveRef.current = null;
            resolve();
        }
        setProgress(prev => ({
            ...prev,
            status: 'Menghentikan proses pengambilan data...'
        }));
    };

    const isV1RateLimitResponse = (text: string) => {
        return /coba\s*lagi\s*(dalam\s*)?5\s*menit|tunggu\s*5\s*menit/i.test(text);
    };

    const runApiFetch = async (customerList: Customer[], version: 'v1' | 'v2' = apiVersion, isResume = false) => {
        if (isFetchingApi || customerList.length === 0) return;

        stopFetchRef.current = false;
        setApiVersion(version);
        setPausedApiVersion(version);
        setIsFetchingApi(true);
        setIsPausedApi(false);
        setPauseReason('');
        setRemainingCustomers([]);
        setShowProgressModal(true);

        const totalCustomersToFetch = customerList.length;
        const incomingIds = new Set(customerList.map(c => c.id));
        let currentFailures: Customer[] = isResume
            ? progress.failed.filter(c => !incomingIds.has(c.id))
            : [];

        if (isResume) {
            setProgress(prev => ({
                ...prev,
                percent: 0,
                status: `[API ${version.toUpperCase()}] Melanjutkan ${totalCustomersToFetch} pelanggan tersisa...`,
                log: prev.log + `\n--- Melanjutkan pengambilan data API ${version.toUpperCase()} (${totalCustomersToFetch} pelanggan tersisa) ---\n`,
                failed: currentFailures
            }));
        } else {
            setProgress({
                percent: 0,
                status: `[API ${version.toUpperCase()}] Memulai pengambilan data ${totalCustomersToFetch} pelanggan...`,
                log: '',
                failed: []
            });
        }

        let wasStopped = false;
        let processedCount = 0;

        try {
            for (let i = 0; i < totalCustomersToFetch; i++) {
                if (stopFetchRef.current) {
                    const remaining = customerList.slice(i);
                    setRemainingCustomers(remaining);
                    setIsPausedApi(true);
                    setPauseReason('Dihentikan manual oleh pengguna.');
                    setProgress(prev => ({
                        ...prev,
                        status: `Proses dihentikan. Tersisa ${remaining.length} pelanggan.`,
                        log: prev.log + `\n⏹ Proses dihentikan oleh pengguna. Tersisa ${remaining.length} pelanggan.\n`,
                        failed: [...currentFailures]
                    }));
                    showToast(`Proses dihentikan. Tersisa ${remaining.length} pelanggan.`);
                    wasStopped = true;
                    break;
                }

                const customer = customerList[i];
                const progressPercentage = Math.round(((i + 1) / totalCustomersToFetch) * 100);
                
                // Skip if bill is already filled
                const existingBill = billingData[customer.id]?.[selectedMonth]?.bill;
                if (existingBill && existingBill > 0) {
                    processedCount++;
                    setProgress(prev => ({
                        percent: progressPercentage,
                        status: `[API ${version.toUpperCase()}] Memproses ${i + 1} dari ${totalCustomersToFetch} pelanggan...`,
                        log: prev.log + `${customer.name}: Sudah ada data (Rp ${existingBill.toLocaleString('id-ID')}) - Lewati\n`,
                        failed: [...currentFailures]
                    }));
                    continue;
                }

                let logMessage = `${customer.name}: `;
                let fetchSuccess = false;
                let hitV1RateLimit = false;
                
                try {
                    // Request ke backend proxy (Express / Netlify Functions) sesuai versi yang dipilih
                    const controller = new AbortController();
                    fetchAbortControllerRef.current = controller;
                    const endpoint = version === 'v2' ? `/api/cekpln-v2?id=${customer.id}` : `/api/cekpln?id=${customer.id}`;
                    let response = await fetch(endpoint, { signal: controller.signal });
                    let rawText = await response.text().catch(() => '');

                    // Jika hosting statis (misal Netlify tanpa Functions) mengembalikan HTML index.html, fallback langsung ke API upstream
                    const looksLikeAppHtml =
                        (response.headers.get('content-type') || '').includes('text/html') &&
                        /<!doctype html|<html/i.test(rawText) &&
                        /Pencatatan Tagihan Listrik|<div id="root">/i.test(rawText);

                    if (looksLikeAppHtml) {
                        const directUrl = version === 'v2'
                            ? `https://api.betabotz.eu.org/api/tools/cekbillpln?apikey=dns18&id=${encodeURIComponent(customer.id)}`
                            : `https://anabot.my.id/api/tools/cekTagihan?noId=${encodeURIComponent(customer.id)}&type=pln&apikey=freeApikey`;
                        response = await fetch(directUrl, { signal: controller.signal });
                        rawText = await response.text().catch(() => '');
                    }

                    let data: any = null;
                    try {
                        data = rawText ? JSON.parse(rawText) : null;
                    } catch {
                        data = {
                            status: false,
                            success: false,
                            httpStatus: response.status,
                            message: "Server penyedia API PLN mengembalikan respons non-JSON.",
                            rawResponse: rawText.slice(0, 300)
                        };
                    }

                    const formatApiResponse = () => {
                        if (data) {
                            try {
                                return JSON.stringify(data);
                            } catch {
                                return String(data);
                            }
                        }
                        const cleaned = rawText.replace(/\s+/g, ' ').trim();
                        return cleaned ? `[HTTP ${response.status}] ${cleaned.slice(0, 300)}` : `[HTTP ${response.status}] (Respons kosong)`;
                    };

                    const bankAdminFee = getBankAdminFee(selectedMonth, selectedYear);

                    if (version === 'v2') {
                        // Penanganan API v2 BetaBotz:
                        // Format respon: { status: true, creator: "BetaBotz", result: { "Jenis": "...", "Nama Pelanggan": "...", "Jumlah Tagihan": "Rp16.962", ... } }
                        if (data?.status && data?.result) {
                            const rawNominal = data.result['Jumlah Tagihan'] || data.result['jumlahTagihan'] || data.result?.nominal || '';
                            const nominalClean = String(rawNominal).split(',')[0];
                            const balance = parseInt(nominalClean.replace(/\D/g, ''), 10);

                            if (!isNaN(balance) && balance > 0) {
                                let newBill = balance + bankAdminFee; // Ditambah Admin Bank sesuai periode (Rp 3.000 s/d Nov 2026, Rp 4.500 mulai Des 2026)
                                
                                // Khusus Mei 2026: Catatan otomatis
                                if (selectedMonth === 'Mei' && selectedYear === '2026') {
                                    handleDataChange(customer.id, 'bill', newBill);
                                    handleDataChange(customer.id, 'notes', 'Penyesuaian biaya kerugian operasional (+3.000)');
                                } else {
                                    handleDataChange(customer.id, 'bill', newBill);
                                }
                                
                                const tarifDaya = data.result['Tarif / Daya'] ? ` (${data.result['Tarif / Daya']})` : '';
                                logMessage += `Berhasil - Tagihan Pokok Rp ${newBill.toLocaleString('id-ID')} (PLN Rp ${balance.toLocaleString('id-ID')} + Admin Bank Rp ${bankAdminFee.toLocaleString('id-ID')})${tarifDaya}`;
                                fetchSuccess = true;
                            } else {
                                const apiResp = formatApiResponse();
                                console.warn(`[Ambil Data V2] Format tidak valid ID ${customer.id}:`, apiResp);
                                currentFailures.push(customer);
                                logMessage += `Gagal - Format tagihan tidak valid (${rawNominal || 'kosong'}).\n  ↳ Respon API: ${apiResp}`;
                            }
                        } else {
                            const apiResp = formatApiResponse();
                            console.warn(`[Ambil Data V2] Gagal ID ${customer.id}:`, apiResp);
                            currentFailures.push(customer);
                            const msg = data?.message || 'Data tagihan tidak ditemukan atau belum terbit.';
                            logMessage += `Gagal - ${msg}\n  ↳ Respon API: ${apiResp}`;
                        }
                    } else {
                        // Penanganan API v1
                        if (data?.success && data?.data?.result) {
                            console.log(`[Frontend v1] Result: ${data.data.result.nama} - ${data.data.result.nominal} (done)`);
                        }

                        if (data?.success && data?.data?.result?.nominal) {
                            const nominalString = data.data.result.nominal.split(',')[0];
                            const balance = parseInt(nominalString.replace(/\D/g, ''), 10);
                            if (!isNaN(balance) && balance > 0) {
                                let newBill = balance + bankAdminFee; // Ditambah Admin Bank sesuai periode (Rp 3.000 s/d Nov 2026, Rp 4.500 mulai Des 2026)
                                
                                if (selectedMonth === 'Mei' && selectedYear === '2026') {
                                    handleDataChange(customer.id, 'bill', newBill);
                                    handleDataChange(customer.id, 'notes', 'Penyesuaian biaya kerugian operasional (+3.000)');
                                } else {
                                    handleDataChange(customer.id, 'bill', newBill);
                                }
                                
                                logMessage += `Berhasil - Tagihan Pokok Rp ${newBill.toLocaleString('id-ID')} (PLN Rp ${balance.toLocaleString('id-ID')} + Admin Bank Rp ${bankAdminFee.toLocaleString('id-ID')})`;
                                fetchSuccess = true;
                            } else {
                                const apiResp = formatApiResponse();
                                console.warn(`[Ambil Data V1] Format tidak valid ID ${customer.id}:`, apiResp);
                                if (isV1RateLimitResponse(`${data?.message || ''} ${rawText} ${apiResp}`)) {
                                    hitV1RateLimit = true;
                                    logMessage += `Terdeteksi Limit API v1 (coba lagi dalam 5 menit).\n  ↳ Respon API: ${apiResp}`;
                                } else {
                                    currentFailures.push(customer);
                                    logMessage += `Gagal - Format tagihan tidak valid.\n  ↳ Respon API: ${apiResp}`;
                                }
                            }
                        } else {
                            const apiResp = formatApiResponse();
                            console.warn(`[Ambil Data V1] Gagal ID ${customer.id}:`, apiResp);
                            const msg = data?.message || (data?.data?.result ? 'Tagihan tidak ditemukan' : 'Layanan API tidak dapat dihubungi');
                            if (isV1RateLimitResponse(`${msg} ${rawText} ${apiResp}`)) {
                                hitV1RateLimit = true;
                                logMessage += `Terdeteksi Limit API v1 (coba lagi dalam 5 menit).\n  ↳ Respon API: ${apiResp}`;
                            } else {
                                currentFailures.push(customer);
                                logMessage += `Gagal - ${msg}\n  ↳ Respon API: ${apiResp}`;
                            }
                        }
                    }
                } catch (error: any) {
                    if (stopFetchRef.current || error?.name === 'AbortError') {
                        const remaining = customerList.slice(i);
                        setRemainingCustomers(remaining);
                        setIsPausedApi(true);
                        setPauseReason('Dihentikan manual oleh pengguna.');
                        setProgress(prev => ({
                            ...prev,
                            status: `Proses dihentikan. Tersisa ${remaining.length} pelanggan.`,
                            log: prev.log + `\n⏹ Proses dihentikan saat memproses ${customer.name}. Tersisa ${remaining.length} pelanggan.\n`,
                            failed: [...currentFailures]
                        }));
                        showToast(`Proses dihentikan. Tersisa ${remaining.length} pelanggan.`);
                        wasStopped = true;
                        break;
                    }

                    const errText = `${error?.message || ''} ${String(error)}`;
                    console.warn(`[Ambil Data ${version.toUpperCase()}] ID ${customer.id}:`, error?.message || error);
                    if (version === 'v1' && isV1RateLimitResponse(errText)) {
                        hitV1RateLimit = true;
                        logMessage += `Terdeteksi Limit API v1 (coba lagi dalam 5 menit).\n  ↳ Detail Error: ${String(error)}`;
                    } else {
                        currentFailures.push(customer);
                        logMessage += `Gagal - ${error?.message || 'Error koneksi'}\n  ↳ Detail Error: ${String(error)}`;
                    }
                } finally {
                    fetchAbortControllerRef.current = null;
                }

                if (hitV1RateLimit) {
                    const remaining = customerList.slice(i);
                    setRemainingCustomers(remaining);
                    setIsPausedApi(true);
                    setPauseReason('Terdeteksi "coba lagi dalam 5 menit" pada API v1.');
                    setProgress(prev => ({
                        percent: Math.round((i / totalCustomersToFetch) * 100),
                        status: `Dihentikan otomatis (API v1: coba lagi dalam 5 menit). Tersisa ${remaining.length} pelanggan.`,
                        log: prev.log + logMessage + `\n⚠️ Terdeteksi "coba lagi dalam 5 menit" pada API v1. Proses dihentikan otomatis. Silakan tunggu 5 menit lalu klik "Lanjutkan" (${remaining.length} pelanggan tersisa).\n`,
                        failed: [...currentFailures]
                    }));
                    showToast(`API v1 limit (coba lagi dalam 5 menit). Proses dihentikan otomatis, tersisa ${remaining.length} pelanggan.`, true);
                    wasStopped = true;
                    break;
                }

                processedCount++;
                setProgress(prev => ({
                    percent: progressPercentage,
                    status: `[API ${version.toUpperCase()}] Memproses ${i + 1} dari ${totalCustomersToFetch} pelanggan...`,
                    log: prev.log + logMessage + '\n',
                    failed: [...currentFailures]
                }));

                // Jika berhasil beri jeda 3 detik, jika gagal beri jeda 1 detik agar tidak menunggu terlalu lama
                if (i < totalCustomersToFetch - 1) {
                    await interruptibleSleep(fetchSuccess ? 3000 : 1000);
                }

                if (stopFetchRef.current) {
                    const remaining = customerList.slice(i + 1);
                    if (remaining.length > 0) {
                        setRemainingCustomers(remaining);
                        setIsPausedApi(true);
                        setPauseReason('Dihentikan manual oleh pengguna.');
                        setProgress(prev => ({
                            ...prev,
                            status: `Proses dihentikan. Tersisa ${remaining.length} pelanggan.`,
                            log: prev.log + `\n⏹ Proses dihentikan oleh pengguna. Tersisa ${remaining.length} pelanggan.\n`,
                            failed: [...currentFailures]
                        }));
                        showToast(`Proses dihentikan. Tersisa ${remaining.length} pelanggan.`);
                        wasStopped = true;
                    }
                    break;
                }
            }
            
            if (!wasStopped) {
                setRemainingCustomers([]);
                setIsPausedApi(false);
                setPauseReason('');
                const successCount = Math.max(0, processedCount - currentFailures.length);
                showToast(`Proses selesai. Berhasil: ${successCount}, Gagal: ${currentFailures.length}.`);
                if (currentFailures.length === 0) {
                    setProgress(prev => ({...prev, percent: 100, status: 'Semua data berhasil diambil!' }));
                    setTimeout(() => setShowProgressModal(false), 2000);
                } else {
                    setProgress(prev => ({...prev, percent: 100, status: `Selesai. Gagal: ${currentFailures.length} pelanggan.` }));
                }
            }
        } finally {
            fetchAbortControllerRef.current = null;
            if (sleepTimerRef.current) {
                clearTimeout(sleepTimerRef.current);
                sleepTimerRef.current = null;
            }
            sleepResolveRef.current = null;
            setIsFetchingApi(false);
        }
    };
    
    // FIX: Type error is resolved by the updated `BillingData` type in `types.ts`.
    const locks: LockStates = useMemo(() => 
        (billingData['--locks--'] && billingData['--locks--'][selectedMonth]) || { billLocked: false, monthFinalized: false },
    [billingData, selectedMonth]);

    const filteredCustomers = useMemo(() => {
        return CUSTOMERS.filter(c => {
            const matchesSearch = c.name.toLowerCase().includes(mobileSearch.toLowerCase()) || c.id.includes(mobileSearch);
            const matchesRt = rtFilter === 'All' || c.rt === rtFilter;
            return matchesSearch && matchesRt;
        });
    }, [mobileSearch, rtFilter]);

    const totals = useMemo(() => {
        let raw = 0, total = 0, paid = 0, adjustmentCount = 0;

        filteredCustomers.forEach(customer => {
            // FIX: Removed type cast and used optional chaining for cleaner, safer access.
            const data = billingData[customer.id]?.[selectedMonth];
            const bill = data?.bill || 0;
            const totalBill = parseInt(calculateAndFormatTotal(bill).replace(/\./g, ''));
            raw += bill;
            total += totalBill;
            if (data?.paid) {
                paid += totalBill;
            }
            if (bill > 0 && selectedMonth === 'Mei' && selectedYear === '2026') {
                adjustmentCount++;
            }
        });
        const rounded = roundBasedOnRule(raw);
        const adjustmentTotal = adjustmentCount * 3000;
        return { raw, rounded, total, paid, adjustmentTotal };
    }, [billingData, selectedMonth, selectedYear, filteredCustomers]);

    const financialSummary = useMemo(() => {
        let totalPokokPaid05 = 0;
        let totalTerbayarPaid05 = 0;
        let totalPokokPaid06 = 0;
        let totalTerbayarPaid06 = 0;

        let totalCount05 = 0;
        let paidCount05 = 0;
        let totalCount06 = 0;
        let paidCount06 = 0;

        CUSTOMERS.forEach(customer => {
            const data = billingData[customer.id]?.[selectedMonth] || {};
            const bill = data.bill || 0;
            
            // Calculate Total Terbayar for this individual customer
            let totalBill = parseInt(calculateAndFormatTotal(bill).replace(/\./g, ''));
            if (selectedMonth === 'Mei' && selectedYear === '2026' && bill > 0) {
                totalBill += 3000;
            }

            if (customer.rt === '05') {
                totalCount05++;
                if (data.paid) {
                    paidCount05++;
                    totalPokokPaid05 += bill;
                    totalTerbayarPaid05 += totalBill;
                }
            } else if (customer.rt === '06') {
                totalCount06++;
                if (data.paid) {
                    paidCount06++;
                    totalPokokPaid06 += bill;
                    totalTerbayarPaid06 += totalBill;
                }
            }
        });

        const totalTerbayarLunasAll = totalTerbayarPaid05 + totalTerbayarPaid06;
        const totalPokokLunasAll = roundBasedOnRule(totalPokokPaid05 + totalPokokPaid06);
        
        // Calculate total adjustment collected from paid citizens
        const totalAdjustmentLunasAll = (selectedMonth === 'Mei' && selectedYear === '2026')
            ? (paidCount05 + paidCount06) * 3000
            : 0;

        // Uang Muda Mudi is the normal billing rounded difference, excluding the special Mei 2026 adjustment
        const uangMudaMudi = totalTerbayarLunasAll - totalPokokLunasAll - totalAdjustmentLunasAll;
        const tambahanAgen = 10000;
        const gajiPetugasTotal = 50000;
        const masukKasMudaMudi = uangMudaMudi + tambahanAgen - gajiPetugasTotal;

        return {
            r05: {
                totalCount: totalCount05,
                paidCount: paidCount05,
                totalPaid: totalTerbayarPaid05,
                totalPokokPaid: totalPokokPaid05
            },
            r06: {
                totalCount: totalCount06,
                paidCount: paidCount06,
                totalPaid: totalTerbayarPaid06,
                totalPokokPaid: totalPokokPaid06
            },
            uangMudaMudi,
            tambahanAgen,
            gajiPetugasTotal,
            masukKasMudaMudi,
            totalTerbayarLunasAll,
            totalPokokLunasAll,
            totalAdjustmentLunasAll
        };
    }, [billingData, selectedMonth, selectedYear]);

    // FIX: Refactored to use the new handleLockDataChange function and ensure type safety.
    const handleConfirmUnlock = () => {
        if (confirmationInput.toUpperCase() !== 'KONFIRMASI') {
            setConfirmationError(true);
            return;
        }
        
        const locksData = billingData['--locks--']!;
        const updatedMonthLock = { ...locksData[selectedMonth] };
        
        if (unlockAction === 'bill') {
            updatedMonthLock.billLocked = false;
        } else if (unlockAction === 'month') {
            updatedMonthLock.monthFinalized = false;
        }
        
        handleLockDataChange(selectedMonth, updatedMonthLock);
        setShowConfirmationModal(false);
        setConfirmationInput('');
        setUnlockAction(null);
    };

    // FIX: Refactored to use the new handleLockDataChange function.
    const handleLockToggle = (type: 'bill' | 'month') => {
        const isLocked = type === 'bill' ? locks.billLocked : locks.monthFinalized;
        if(isLocked){
            setUnlockAction(type);
            setShowConfirmationModal(true);
        } else {
            const updatedLockState = { ...locks, [type === 'bill' ? 'billLocked' : 'monthFinalized']: true };
            handleLockDataChange(selectedMonth, updatedLockState);
        }
    };

    const renderBillingRow = (customer: Customer, index: number) => {
        // FIX: Removed type cast and used optional chaining for cleaner, safer access.
        const data = billingData[customer.id]?.[selectedMonth] || {};
        const total = calculateAndFormatTotal(data.bill || 0);
        
        return (
             <tr key={customer.id} className={`transition-colors duration-500 ${data.paid ? 'bg-green-100' : 'bg-white'}`}>
                <td className="border px-4 py-2 text-center align-middle">{index + 1}</td>
                <td className="border px-4 py-2 align-middle">{customer.id}</td>
                <td className="border px-4 py-2 align-middle font-semibold">
                    <div className="flex items-center gap-2">
                        <span>{customer.name}</span>
                        {customer.rt && (
                            <span className={`text-[10px] px-1.5 py-0.5 rounded font-black tracking-wide whitespace-nowrap ${
                                customer.rt === '05' ? 'bg-cyan-100 text-cyan-800 border border-cyan-200' : 'bg-purple-100 text-purple-800 border border-purple-200'
                            }`}>
                                RT {customer.rt}
                            </span>
                        )}
                    </div>
                </td>
                <td className="border px-4 py-2 align-middle">
                    <div className="flex items-center justify-center gap-1">
                        <input type="number" value={data.bill || ''} onChange={(e) => handleDataChange(customer.id, 'bill', parseInt(e.target.value) || 0)} disabled={locks.billLocked || locks.monthFinalized} className="w-32 mx-auto form-input p-1 rounded border-gray-300 text-center" />
                        {selectedMonth === 'Mei' && selectedYear === '2026' && <span className="text-red-500 font-bold text-xs" title="Tunjangan khusus Mei 2026">+3000</span>}
                    </div>
                </td>
                <td className="border px-4 py-2 text-center align-middle font-semibold">
                    {selectedMonth === 'Mei' && selectedYear === '2026' && data.bill ? (
                        <div className="flex flex-col">
                            <span className="text-black">{total}</span>
                            <span className="text-red-600">{(parseInt(total.replace(/\./g, '')) + 3000).toLocaleString('id-ID')}</span>
                        </div>
                    ) : total}
                </td>
                <td className="border px-4 py-2 text-center align-middle">
                    <div className="flex flex-col items-center justify-center">
                        <input type="checkbox" checked={data.paid || false} onChange={(e) => handleDataChange(customer.id, 'paid', e.target.checked)} disabled={locks.monthFinalized} className="form-checkbox h-5 w-5 text-blue-600"/>
                        {data.paid && data.officer && <span className="text-[10px] text-gray-500 mt-1">{data.officer}</span>}
                    </div>
                </td>
                <td className="border px-4 py-2 align-middle">
                    <textarea 
                        value={data.notes || ''} 
                        onChange={(e) => handleDataChange(customer.id, 'notes', e.target.value)} 
                        disabled={locks.monthFinalized} 
                        className="w-full form-textarea p-1 rounded border-gray-300 text-xs min-h-[40px] resize-y" 
                        rows={2}
                    />
                </td>
            </tr>
        );
    };

    const renderMobileCard = (customer: Customer) => {
        // FIX: Removed type cast and used optional chaining for cleaner, safer access.
        const data = billingData[customer.id]?.[selectedMonth] || {};
        const total = calculateAndFormatTotal(data.bill || 0);
        
        return (
            <div key={customer.id} className={`bg-white rounded-xl shadow-md p-4 mb-4 relative overflow-hidden`}>
                <div className={`absolute top-0 left-0 h-full w-full bg-green-200 transition-transform duration-500 ease-in-out ${data.paid ? 'scale-x-100' : 'scale-x-0'}`} style={{transformOrigin: 'center'}}></div>
                <div className="relative z-10">
                    <div className="flex justify-between items-start">
                        <div>
                            <div className="flex items-center gap-2 flex-wrap">
                                <h5 className="font-bold text-lg">{customer.name}</h5>
                                {customer.rt && (
                                    <span className={`text-[10px] px-1.5 py-0.5 rounded font-black tracking-wide whitespace-nowrap ${
                                        customer.rt === '05' ? 'bg-cyan-100 text-cyan-800 border border-cyan-200' : 'bg-purple-100 text-purple-800 border border-purple-200'
                                    }`}>
                                        RT {customer.rt}
                                    </span>
                                )}
                            </div>
                            <p className="text-gray-500 text-sm">{customer.id}</p>
                        </div>
                        <span className={`px-2 py-1 text-xs font-semibold rounded-full ${data.paid ? 'bg-green-500 text-white' : 'bg-gray-200 text-gray-800'}`}>{data.paid ? 'Lunas' : 'Belum Lunas'}</span>
                    </div>
                    <hr className="my-3" />
                    <div className="mb-3">
                        <label className="text-sm text-gray-600">Tagihan Pokok (Rp) {selectedMonth === 'Mei' && selectedYear === '2026' && <span className="text-red-500 font-bold text-xs ml-1">+3000</span>}</label>
                        <input type="number" value={data.bill || ''} onChange={(e) => handleDataChange(customer.id, 'bill', parseInt(e.target.value) || 0)} disabled={locks.billLocked || locks.monthFinalized} className="w-full mt-1 p-2 border rounded-md" />
                    </div>
                    <div className="text-right mb-3">
                        {selectedMonth === 'Mei' && selectedYear === '2026' && data.bill ? (
                            <div className="flex flex-col">
                                <span className="text-black text-xs">Normal: {total}</span>
                                <strong>Total Baru: <span className="text-xl text-red-600">{(parseInt(total.replace(/\./g, '')) + 3000).toLocaleString('id-ID')}</span></strong>
                            </div>
                        ) : (
                            <strong>Total: <span className="text-xl">{total}</span></strong>
                        )}
                    </div>
                    <div className="flex items-center justify-between">
                         <div className="flex items-center">
                            <div className="flex flex-col items-start mr-2">
                                <div className="flex items-center">
                                    <input type="checkbox" id={`paid-${customer.id}`} checked={data.paid || false} onChange={(e) => handleDataChange(customer.id, 'paid', e.target.checked)} disabled={locks.monthFinalized} className="h-5 w-5 text-blue-600 rounded mr-2"/>
                                    <label htmlFor={`paid-${customer.id}`}>Lunas</label>
                                </div>
                                {data.paid && data.officer && <span className="text-[10px] text-gray-500 ml-7">{data.officer}</span>}
                            </div>
                         </div>
                        <textarea 
                            value={data.notes || ''} 
                            placeholder="Catatan..." 
                            onChange={(e) => handleDataChange(customer.id, 'notes', e.target.value)} 
                            disabled={locks.monthFinalized} 
                            className="w-1/2 p-2 border rounded-md text-sm min-h-[60px] resize-y" 
                            rows={2}
                        />
                    </div>
                </div>
            </div>
        );
    };
    
    return (
        <div className="container mx-auto p-4 md:p-6">
             {isLoading && <Spinner />}
             <Toast message={toast.message} show={toast.show} isError={toast.isError} onClose={() => setToast(t => ({...t, show: false}))} />

            <header className="text-center mb-6">
                <h1 className="text-4xl font-extrabold text-gray-800">Pencatatan Tagihan Listrik</h1>
                <div className="flex items-center justify-center text-lg text-gray-600 mt-2">
                    <span>Wilayah Tegal Ngandong - Tahun</span>
                    <select value={selectedYear} onChange={e => setSelectedYear(e.target.value)} className="ml-2 p-1 border rounded-md">
                        {Array.from({length: 11}, (_, i) => new Date().getFullYear() - 5 + i).map(year => 
                            <option key={year} value={year}>{year}</option>
                        )}
                    </select>
                </div>
                <div className="mt-2 inline-flex items-center bg-blue-50 px-3 py-1 rounded-full border border-blue-100 shadow-sm max-w-full">
                    <span className="text-blue-700 text-xs font-medium mr-2 whitespace-nowrap">Petugas Aktif:</span>
                    <span className="text-blue-900 font-bold text-sm mr-3 truncate">{officerName || 'Belum dipilih'}</span>
                    <button onClick={() => {setOfficerInput(officerName); setShowOfficerModal(true);}} className="text-blue-500 hover:text-blue-700 text-[10px] underline whitespace-nowrap">Ganti</button>
                </div>
            </header>

            {/* Controls */}
            <div className="bg-white rounded-xl shadow-lg p-4 mb-6">
                <div className="flex flex-col md:flex-row items-center justify-between gap-4">
                    <div className="flex items-center">
                        <label className="font-medium mr-2">Bulan:</label>
                        <select value={selectedMonth} onChange={e => setSelectedMonth(e.target.value)} className="p-2 border rounded-md">
                            {MONTHS.map(month => <option key={month} value={month}>{month}</option>)}
                        </select>
                    </div>
                    <div className="flex flex-wrap items-center justify-center md:justify-end gap-2">
                        <button onClick={() => exportToExcel(getReportData(billingData, selectedMonth, selectedYear), selectedMonth, selectedYear)} className="bg-green-500 hover:bg-green-600 text-white font-bold py-2 px-4 rounded-lg transition duration-300">Simpan ke Excel</button>
                        <button onClick={() => exportToPdf(getReportData(billingData, selectedMonth, selectedYear), selectedMonth, selectedYear)} className="bg-red-500 hover:bg-red-600 text-white font-bold py-2 px-4 rounded-lg transition duration-300">Simpan ke PDF</button>
                        <button onClick={() => handleLockToggle('month')} className={`font-bold py-2 px-4 rounded-lg transition duration-300 ${locks.monthFinalized ? 'bg-yellow-400 hover:bg-yellow-500' : 'bg-blue-500 hover:bg-blue-600 text-white'}`}>{locks.monthFinalized ? 'Buka Laporan' : 'Kunci Laporan'}</button>
                        <button onClick={() => setShowOfficerManageModal(true)} className="bg-purple-500 hover:bg-purple-600 text-white font-bold py-2 px-4 rounded-lg transition duration-300">Kelola Petugas</button>
                        <button 
                            onClick={() => { fetchMyIp(); setShowIpModal(true); }} 
                            className="bg-sky-600 hover:bg-sky-700 text-white font-bold py-2 px-3.5 rounded-lg transition duration-300 flex items-center gap-1.5 shadow-md text-sm"
                            title="Cek IP address perangkat untuk whitelist"
                        >
                            <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M21 12a9 9 0 01-9 9m9-9a9 9 0 00-9-9m9 9H3m9 9a9 9 0 01-9-9m9 9c1.657 0 3-4.03 3-9s-1.343-9-3-9m0 18c-1.657 0-3-4.03-3-9s1.343-9 3-9m-9 9a9 9 0 019-9" />
                            </svg>
                            My IP
                        </button>
                        <a href="/payment.html" target="_blank" rel="noopener noreferrer" className="bg-indigo-600 hover:bg-indigo-700 text-white font-bold py-2 px-4 rounded-lg transition duration-300 flex items-center gap-1.5 shadow-md">
                            <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 18h.01M8 21h8a2 2 0 002-2V5a2 2 0 00-2-2H8a2 2 0 00-2 2v14a2 2 0 002 2z" />
                            </svg>
                            Payment
                        </a>
                        <button onClick={() => auth.signOut()} className="border border-red-500 text-red-500 hover:bg-red-500 hover:text-white font-bold py-2 px-4 rounded-lg transition duration-300">Logout</button>
                    </div>
                </div>
            </div>

            {/* Keterangan Khusus Bulan Desember 2026 (Hanya Desember agar petugas tidak bingung) */}
            {selectedMonth === 'Desember' && selectedYear === '2026' && (
                <div className="bg-amber-50 border-l-4 border-amber-500 text-amber-900 rounded-xl shadow-md p-4 mb-6 flex items-start gap-3">
                    <svg xmlns="http://www.w3.org/2000/svg" className="h-6 w-6 text-amber-600 shrink-0 mt-0.5" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                        <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M13 16h-1v-4h-1m1-4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z" />
                    </svg>
                    <div className="text-sm">
                        <p className="font-bold text-amber-900">Informasi Perubahan Biaya Admin Bank (Mulai Desember 2026)</p>
                        <p className="text-amber-800 mt-0.5 leading-relaxed">
                            Per bulan <strong>Desember 2026</strong>, biaya <strong>Admin Bank</strong> naik dari <strong>Rp 3.000</strong> menjadi <strong>Rp 4.500</strong> (sudah otomatis masuk ke dalam <em>Tagihan Pokok</em>). Biaya <strong>Admin Muda-Mudi</strong> tetap <strong>Rp 2.000</strong>.
                        </p>
                    </div>
                </div>
            )}

            {/* API & Import */}
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6 mb-6">
                 <div className="bg-white rounded-xl shadow-lg p-5 flex flex-col justify-between">
                    <div>
                        <div className="flex items-center justify-between mb-2">
                            <h3 className="text-lg font-bold text-gray-800 flex items-center gap-2">
                                <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5 text-blue-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M13 10V3L4 14h7v7l9-11h-7z" />
                                </svg>
                                Ambil Data Otomatis (API)
                            </h3>
                            <span className="text-[11px] bg-blue-100 text-blue-800 font-bold px-2 py-0.5 rounded-full">Tersedia v2 & v1</span>
                        </div>
                        <p className="text-gray-600 text-sm mb-4">
                            Tarik tagihan pokok pelanggan secara otomatis dari API PLN. Gunakan <strong>Ambil Data v2</strong> (BetaBotz) untuk koneksi terbaru.
                        </p>
                    </div>

                    <div className="flex flex-wrap items-center gap-2.5 pt-3 border-t border-gray-100">
                        {/* Tombol Ambil Data v2 */}
                        <button 
                            onClick={() => {
                                setApiVersion('v2');
                                setShowApiCodeModal(true);
                            }} 
                            disabled={locks.billLocked || locks.monthFinalized || isFetchingApi} 
                            className="flex-1 min-w-[140px] bg-gradient-to-r from-emerald-600 to-teal-600 hover:from-emerald-700 hover:to-teal-700 text-white font-bold py-2.5 px-3.5 rounded-xl shadow-md hover:shadow-lg transition-all duration-200 disabled:opacity-50 disabled:cursor-not-allowed flex items-center justify-center gap-2 text-sm"
                        >
                            <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2.5} d="M13 10V3L4 14h7v7l9-11h-7z" />
                            </svg>
                            Ambil Data v2
                        </button>

                        {/* Tombol Ambil Data v1 */}
                        <button 
                            onClick={() => {
                                setApiVersion('v1');
                                setShowApiCodeModal(true);
                            }} 
                            disabled={locks.billLocked || locks.monthFinalized || isFetchingApi} 
                            className="bg-yellow-500 hover:bg-yellow-600 text-white font-bold py-2.5 px-3 rounded-xl shadow transition-all duration-200 disabled:opacity-50 disabled:cursor-not-allowed text-xs flex items-center justify-center gap-1"
                            title="Gunakan API v1 sebelumnya"
                        >
                            <span>v1 (Lama)</span>
                        </button>

                        {/* Tombol My IP */}
                        <button 
                            onClick={() => {
                                fetchMyIp();
                                setShowIpModal(true);
                            }} 
                            className="bg-sky-100 hover:bg-sky-200 text-sky-800 font-bold py-2.5 px-3 rounded-xl border border-sky-300 transition-all duration-200 text-xs flex items-center justify-center gap-1.5 shadow-sm"
                            title="Cek IP address perangkat Anda"
                        >
                            <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-sky-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M9.75 17L9 20l-1 1h8l-1-1-.75-3M3 13h18M5 17h14a2 2 0 002-2V5a2 2 0 00-2-2H5a2 2 0 00-2 2v10a2 2 0 002 2z" />
                            </svg>
                            <span>My IP</span>
                        </button>
                    </div>

                    {isFetchingApi && (
                        <div className="mt-3 p-3 bg-blue-50 border border-blue-200 rounded-xl flex flex-wrap items-center justify-between gap-2">
                            <span className="text-xs font-semibold text-blue-800">Pengambilan data API {apiVersion.toUpperCase()} sedang berjalan...</span>
                            <div className="flex items-center gap-2">
                                <button
                                    onClick={() => setShowProgressModal(true)}
                                    className="bg-blue-600 hover:bg-blue-700 text-white font-bold py-1.5 px-3 rounded-lg text-xs"
                                >
                                    Lihat Log
                                </button>
                                <button
                                    onClick={handleStopApiFetch}
                                    className="bg-red-600 hover:bg-red-700 text-white font-bold py-1.5 px-3 rounded-lg text-xs"
                                >
                                    Stop Proses
                                </button>
                            </div>
                        </div>
                    )}

                    {!isFetchingApi && isPausedApi && remainingCustomers.length > 0 && (
                        <div className="mt-3 p-3 bg-amber-50 border border-amber-300 rounded-xl flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
                            <div className="text-xs text-amber-900">
                                <p className="font-bold">Pengambilan API {pausedApiVersion.toUpperCase()} dijeda ({remainingCustomers.length} pelanggan tersisa)</p>
                                {pauseReason && <p className="text-amber-800 mt-0.5">{pauseReason}</p>}
                            </div>
                            <div className="flex items-center gap-2 shrink-0">
                                <button
                                    onClick={() => runApiFetch(remainingCustomers, pausedApiVersion, true)}
                                    disabled={locks.billLocked || locks.monthFinalized}
                                    className="bg-emerald-600 hover:bg-emerald-700 text-white font-bold py-2 px-3 rounded-lg text-xs shadow disabled:opacity-50"
                                >
                                    Lanjutkan ({remainingCustomers.length})
                                </button>
                                <button
                                    onClick={() => {
                                        setIsPausedApi(false);
                                        setPauseReason('');
                                        setRemainingCustomers([]);
                                    }}
                                    className="bg-gray-200 hover:bg-gray-300 text-gray-700 font-bold py-2 px-2.5 rounded-lg text-xs"
                                    title="Batalkan antrean yang dijeda"
                                >
                                    Reset
                                </button>
                            </div>
                        </div>
                    )}
                </div>
                <div className="bg-white rounded-xl shadow-lg p-4 flex flex-col">
                    <h3 className="text-lg font-semibold mb-2">Impor Data dari Excel</h3>
                    <p className="text-gray-600 text-sm mb-3 flex-grow">Unggah file Excel dengan data tagihan. Pastikan format file sesuai dengan template.</p>
                    <div className="flex flex-wrap items-center gap-2">
                        <button onClick={() => exportToExcel(CUSTOMERS.map(c => ({ 'ID Pelanggan': c.id, 'Tagihan Pokok (Rp)': '' })), 'Template', '')} className="border border-blue-500 text-blue-500 hover:bg-blue-500 hover:text-white font-bold py-2 px-4 rounded-lg transition duration-300">Download Template</button>
                        <label htmlFor="import-excel" className={`border border-gray-500 text-gray-600 font-bold py-2 px-4 rounded-lg transition duration-300 ${locks.billLocked || locks.monthFinalized ? 'cursor-not-allowed opacity-50' : 'cursor-pointer hover:bg-gray-500 hover:text-white'}`}>Upload dari Excel</label>
                        <input type="file" id="import-excel" className="hidden" onChange={handleImportExcel} accept=".xlsx, .xls" disabled={locks.billLocked || locks.monthFinalized}/>
                    </div>
                </div>
            </div>

            {/* Focus Mode RT Filter & Search Bar */}
            <div className="bg-white rounded-xl shadow-lg p-5 mb-6 border border-gray-100">
                <div className="flex flex-col md:flex-row items-center justify-between gap-4">
                    {/* Focus Mode Slider / Segmented Controls */}
                    <div className="w-full md:w-auto flex flex-col sm:flex-row items-center gap-3">
                        <span className="text-sm font-bold text-gray-700 flex items-center gap-1.5 uppercase tracking-wider">
                            <span className="relative flex h-2.5 w-2.5">
                                <span className="animate-ping absolute inline-flex h-full w-full rounded-full bg-blue-400 opacity-75"></span>
                                <span className="relative inline-flex rounded-full h-2.5 w-2.5 bg-blue-500"></span>
                            </span>
                            Fokus RT:
                        </span>
                        
                        <div className="relative flex bg-gray-100 p-1 rounded-xl w-full sm:w-auto border border-gray-200">
                            {[
                                { key: 'All', label: 'Semua RT' },
                                { key: '05', label: 'RT 05' },
                                { key: '06', label: 'RT 06' }
                            ].map((option) => {
                                const isActive = rtFilter === option.key;
                                return (
                                    <button
                                        key={option.key}
                                        onClick={() => setRtFilter(option.key as any)}
                                        className={`relative px-6 py-2.5 text-xs sm:text-sm font-extrabold rounded-lg transition-colors duration-200 z-10 w-full sm:w-auto tracking-wide ${
                                            isActive ? 'text-blue-600' : 'text-gray-500 hover:text-gray-700'
                                        }`}
                                    >
                                        {isActive && (
                                            <motion.div
                                                layoutId="activeRtSlide"
                                                transition={{ type: 'spring', stiffness: 380, damping: 30 }}
                                                className="absolute inset-0 bg-white rounded-lg shadow-sm z-[-1] border border-gray-100"
                                            />
                                        )}
                                        {option.label}
                                    </button>
                                );
                            })}
                        </div>
                    </div>

                    {/* Integrated Search Box and View Toggle */}
                    <div className="w-full md:w-auto flex items-center gap-3">
                        <div className="relative w-full md:w-80">
                            <div className="absolute inset-y-0 left-0 pl-3.5 flex items-center pointer-events-none">
                                <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-gray-400" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2.5} d="M21 21l-6-6m2-5a7 7 0 11-14 0 7 7 0 0114 0z" />
                                </svg>
                            </div>
                            <input
                                type="search"
                                value={mobileSearch}
                                onChange={e => setMobileSearch(e.target.value)}
                                className="pl-10 pr-4 py-2.5 border border-gray-300 rounded-xl w-full text-sm focus:outline-none focus:ring-2 focus:ring-blue-500 shadow-sm leading-tight"
                                placeholder="Cari nama atau ID pelanggan..."
                            />
                        </div>
                        
                        <button 
                            onClick={() => setIsMobileTableView(v => !v)} 
                            className="p-2.5 border border-blue-200 bg-blue-50 text-blue-600 rounded-xl hover:bg-blue-100 transition-colors duration-300 sm:hidden flex-shrink-0"
                            title="Format Tampilan"
                        >
                            <svg xmlns="http://www.w3.org/2000/svg" width="20" height="20" fill="currentColor" viewBox="0 0 16 16">
                                { isMobileTableView ? (
                                    <path d="M14.5 3a.5.5 0 0 1 .5.5v9a.5.5 0 0 1-.5.5h-13a.5.5 0 0 1-.5-.5v-9a.5.5 0 0 1 .5-.5h13zm-13-1A1.5 1.5 0 0 0 0 3.5v9a1.5 1.5 0 0 0 1.5 14h13a1.5 1.5 0 0 0 1.5-1.5v-9A1.5 1.5 0 0 0 14.5 2H2a2 2 0 0 1-2-2V2zm15 2h-4v3h4V4zm0 4h-4v3h4V8zm0 4h-4v3h3a1 1 0 0 0 1-1v-2zm-5 3v-3H6v3h4zm-5 0v-3H1v2a1 1 0 0 0 1 1h3zm-4-4h4V8H1v3zm0-4h4V4H1v3zm5-3v3h4V4H6zm5 0v3h4V4h-4z"/>
                                ) : (
                                    <path d="M0 2a2 2 0 0 1 2-2h12a2 2 0 0 1 2 2v12a2 2 0 0 1-2 2H2a2 2 0 0 1-2-2V2zm15 2h-4v3h4V4zm0 4h-4v3h4V8zm0 4h-4v3h3a1 1 0 0 0 1-1v-2zm-5 3v-3H6v3h4zm-5 0v-3H1v2a1 1 0 0 0 1 1h3zm-4-4h4V8H1v3zm0-4h4V4H1v3zm5-3v3h4V4H6zm5 0v3h4V4h-4z"/>
                                )}
                            </svg>
                        </button>
                    </div>
                </div>
            </div>

            {/* Desktop Table View */}
            <div className={`bg-white rounded-xl shadow-lg overflow-auto ${isMobileTableView ? 'block' : 'hidden sm:block'}`}>
                <table className="w-full text-sm text-left text-gray-500">
                    <thead className="text-xs text-gray-700 uppercase bg-gray-100 sticky top-0">
                        <tr>
                            <th className="px-4 py-3">No</th><th className="px-4 py-3">ID Pelanggan</th><th className="px-4 py-3">Nama</th>
                            <th className="px-4 py-3 text-center">
                                <div className="flex items-center justify-center gap-2">
                                    <span>Tagihan Pokok</span>
                                    <button onClick={() => handleLockToggle('bill')} disabled={locks.monthFinalized} className={`p-1 rounded-full ${locks.billLocked ? 'bg-red-200 text-red-700' : 'bg-green-200 text-green-700'} disabled:opacity-50`}>
                                        {locks.billLocked ? <LockIcon className="w-4 h-4" /> : <UnlockIcon className="w-4 h-4" />}
                                    </button>
                                </div>
                            </th>
                            <th className="px-4 py-3 text-center">Total (Rp)</th><th className="px-4 py-3 text-center">Lunas</th><th className="px-4 py-3">Catatan</th>
                        </tr>
                    </thead>
                    <tbody>
                        {filteredCustomers.length === 0 ? (
                            <tr>
                                <td colSpan={7} className="text-center py-10 text-gray-400 font-medium bg-gray-50/50">
                                    Tidak ada data pelanggan yang sesuai dengan pencarian atau filter RT.
                                </td>
                            </tr>
                        ) : (
                            filteredCustomers.map((customer, index) => renderBillingRow(customer, index))
                        )}
                    </tbody>
                    <tfoot className="font-semibold text-gray-800 bg-gray-100">
                         <tr className="bg-gray-100 border-t-2 border-gray-300">
                            <td colSpan={3} className="text-right px-4 py-2 font-bold uppercase text-gray-700">Total Keseluruhan (Normal)</td>
                            <td className="text-center px-4 py-2 text-gray-700">
                                <div className="font-bold">{totals.rounded.toLocaleString('id-ID')}</div>
                                <div className="text-xs text-gray-500">(Asli: {totals.raw.toLocaleString('id-ID')})</div>
                            </td>
                            <td className="text-center px-4 py-2 font-bold text-gray-700">{totals.total.toLocaleString('id-ID')}</td>
                            <td colSpan={2}></td>
                        </tr>
                        {selectedMonth === 'Mei' && selectedYear === '2026' && (
                             <tr className="bg-red-50 border-t-2 border-red-200">
                                <td colSpan={3} className="text-right px-4 py-2 text-red-700 font-black uppercase">Total Setelah Penyesuaian</td>
                                <td className="text-center px-4 py-2 text-red-700 font-bold">{(totals.rounded + totals.adjustmentTotal).toLocaleString('id-ID')}</td>
                                <td className="text-center px-4 py-2 text-red-700 font-bold">{(totals.total + totals.adjustmentTotal).toLocaleString('id-ID')}</td>
                                <td colSpan={2}></td>
                             </tr>
                         )}
                        {selectedMonth === 'Mei' && selectedYear === '2026' ? (
                            <>
                                <tr className="bg-emerald-50 border-t-2 border-emerald-200">
                                    <td colSpan={4} className="text-right px-4 py-2 font-bold text-emerald-800 uppercase text-xs">Total Lunas (Normal)</td>
                                    <td className="text-center px-4 py-2 font-bold text-emerald-800">
                                        {totals.paid.toLocaleString('id-ID')}
                                    </td>
                                    <td colSpan={2}></td>
                                </tr>
                                <tr className="bg-green-100 border-t-2 border-green-200">
                                    <td colSpan={4} className="text-right px-4 py-2 font-bold text-green-800 uppercase text-xs">Total Lunas (Sudah Penyesuaian)</td>
                                    <td className="text-center px-4 py-2 font-bold text-green-800">
                                        {(totals.paid + (filteredCustomers.filter(c => billingData[c.id]?.[selectedMonth]?.paid && (billingData[c.id]?.[selectedMonth]?.bill || 0) > 0).length * 3000)).toLocaleString('id-ID')}
                                    </td>
                                    <td colSpan={2}></td>
                                </tr>
                            </>
                        ) : (
                            <tr className="bg-green-100 border-t-2 border-green-200">
                                <td colSpan={4} className="text-right px-4 py-2 font-bold text-green-800 uppercase text-xs">Total Lunas</td>
                                <td className="text-center px-4 py-2 font-bold text-green-800">
                                    {totals.paid.toLocaleString('id-ID')}
                                </td>
                                <td colSpan={2}></td>
                            </tr>
                        )}
                    </tfoot>
                </table>
            </div>

            {/* Mobile Card View */}
            <div className={`sm:hidden ${isMobileTableView ? 'hidden' : 'block'}`}>
                {filteredCustomers.map(renderMobileCard)}
                <div className="bg-white rounded-xl shadow-lg p-4 mt-4">
                     <h4 className="text-md font-bold text-center mb-3">RINGKASAN</h4>
                     <div className="space-y-2 text-sm">
                        <div className="flex justify-between text-gray-600"><span>Total Keseluruhan (Normal):</span><span className="font-bold">{totals.total.toLocaleString('id-ID')}</span></div>
                        {selectedMonth === 'Mei' && selectedYear === '2026' && (
                            <div className="flex justify-between text-red-600 font-bold border-t pt-1">
                                <span>Total Setelah Penyesuaian:</span>
                                <span>{(totals.total + totals.adjustmentTotal).toLocaleString('id-ID')}</span>
                            </div>
                        )}
                        <hr className="my-2"/>
                        {selectedMonth === 'Mei' && selectedYear === '2026' ? (
                            <>
                                <div className="flex justify-between text-emerald-600 border-t pt-1">
                                    <span>Total Lunas (Normal):</span>
                                    <span className="font-bold">{totals.paid.toLocaleString('id-ID')}</span>
                                </div>
                                <div className="flex justify-between text-green-600 border-t pt-1">
                                    <span>Total Lunas (Sudah Penyesuaian):</span>
                                    <span className="font-bold font-black">
                                        {(totals.paid + (filteredCustomers.filter(c => billingData[c.id]?.[selectedMonth]?.paid && (billingData[c.id]?.[selectedMonth]?.bill || 0) > 0).length * 3000)).toLocaleString('id-ID')}
                                    </span>
                                </div>
                            </>
                        ) : (
                            <div className="flex justify-between text-green-600 border-t pt-1">
                                <span>Total Lunas:</span>
                                <span className="font-bold">{totals.paid.toLocaleString('id-ID')}</span>
                            </div>
                        )}
                     </div>
                </div>
            </div>

            {/* SECTION: RINGKASAN REKAP RT DAN BAGI HASIL */}
            <div className="mt-8 grid grid-cols-1 md:grid-cols-3 gap-6">
                
                {/* RT 05 Summary Box */}
                <div className="bg-gradient-to-br from-cyan-50 to-cyan-100 border border-cyan-200 rounded-2xl shadow-md p-6 flex flex-col justify-between hover:shadow-lg transition duration-300">
                    <div>
                        <div className="flex justify-between items-center mb-4">
                            <span className="text-sm font-black text-cyan-800 uppercase tracking-wider bg-cyan-200 px-2.5 py-1 rounded-full">RT 05</span>
                            <span className="text-xs font-semibold text-gray-500 font-mono">Petugas 1</span>
                        </div>
                        <h4 className="text-2xl font-extrabold text-cyan-900 mb-6 font-sans">Rincian RT 05</h4>
                        <div className="space-y-4">
                            <div className="flex justify-between items-baseline border-b border-cyan-200/50 pb-2">
                                <span className="text-sm text-cyan-800 font-medium">Status Lunas:</span>
                                <div className="text-right">
                                    <span className="text-2xl font-black text-cyan-900">{financialSummary.r05.paidCount}</span>
                                    <span className="text-cyan-700 font-semibold"> / {financialSummary.r05.totalCount} Warga</span>
                                </div>
                            </div>
                            <div className="flex justify-between items-baseline pt-2">
                                <span className="text-sm text-cyan-800 font-medium">Total Terbayar (Lunas):</span>
                                <span className="text-xl font-black text-cyan-900">Rp {financialSummary.r05.totalPaid.toLocaleString('id-ID')}</span>
                            </div>
                        </div>
                    </div>
                </div>

                {/* RT 06 Summary Box */}
                <div className="bg-gradient-to-br from-purple-50 to-purple-100 border border-purple-200 rounded-2xl shadow-md p-6 flex flex-col justify-between hover:shadow-lg transition duration-300">
                    <div>
                        <div className="flex justify-between items-center mb-4">
                            <span className="text-sm font-black text-purple-800 uppercase tracking-wider bg-purple-200 px-2.5 py-1 rounded-full">RT 06</span>
                            <span className="text-xs font-semibold text-gray-500 font-mono">Petugas 2</span>
                        </div>
                        <h4 className="text-2xl font-extrabold text-purple-900 mb-6 font-sans">Rincian RT 06</h4>
                        <div className="space-y-4">
                            <div className="flex justify-between items-baseline border-b border-purple-200/50 pb-2">
                                <span className="text-sm text-purple-800 font-medium">Status Lunas:</span>
                                <div className="text-right">
                                    <span className="text-2xl font-black text-purple-900">{financialSummary.r06.paidCount}</span>
                                    <span className="text-purple-700 font-semibold"> / {financialSummary.r06.totalCount} Warga</span>
                                </div>
                            </div>
                            <div className="flex justify-between items-baseline pt-2">
                                <span className="text-sm text-purple-800 font-medium">Total Terbayar (Lunas):</span>
                                <span className="text-xl font-black text-purple-900">Rp {financialSummary.r06.totalPaid.toLocaleString('id-ID')}</span>
                            </div>
                        </div>
                    </div>
                </div>

                {/* Penyaluran Bagi Hasil Box */}
                <div className="bg-gradient-to-br from-emerald-50 to-emerald-100 border border-emerald-200 rounded-2xl shadow-md p-6 hover:shadow-lg transition duration-300 md:col-span-1">
                    <div className="flex justify-between items-center mb-4">
                        <span className="text-sm font-black text-emerald-800 uppercase tracking-wider bg-emerald-200 px-2.5 py-1 rounded-full font-sans">BAGI HASIL</span>
                        <span className="text-xs font-semibold text-gray-500 font-mono">Pooling Kas</span>
                    </div>
                    <h4 className="text-2xl font-extrabold text-emerald-900 mb-4 font-sans">Penyaluran Bagi Hasil</h4>
                    <div className="space-y-3 text-sm">
                        <div className="flex justify-between text-gray-700">
                            <span>Total Terbayar Lunas (RT 5 + 6):</span>
                            <span className="font-semibold">Rp {financialSummary.totalTerbayarLunasAll.toLocaleString('id-ID')}</span>
                        </div>
                        {selectedMonth === 'Mei' && selectedYear === '2026' && (
                            <div className="flex justify-between items-start text-xs bg-amber-50 border border-amber-200 p-2.5 rounded-xl text-amber-900 mt-1">
                                <div className="flex flex-col pr-2">
                                    <span className="font-bold">Penyesuaian (100% ke Agen):</span>
                                    <span className="text-[10px] text-amber-700 leading-tight">Menutup kerugian bulan lalu akibat kesalahan data ({financialSummary.r05.paidCount + financialSummary.r06.paidCount} warga × Rp 3.000)</span>
                                </div>
                                <span className="font-extrabold whitespace-nowrap text-red-600">- Rp {(financialSummary.totalAdjustmentLunasAll || 0).toLocaleString('id-ID')}</span>
                            </div>
                        )}
                        <div className="flex justify-between text-gray-700">
                            <span>Total Tagihan Pokok Lunas:</span>
                            <span className="font-semibold">Rp {financialSummary.totalPokokLunasAll.toLocaleString('id-ID')}</span>
                        </div>
                        <hr className="border-emerald-200" />
                        <div className="flex justify-between text-emerald-800 font-bold">
                            <span>Uang Muda Mudi (Pembulatan):</span>
                            <span>Rp {financialSummary.uangMudaMudi.toLocaleString('id-ID')}</span>
                        </div>
                        <div className="flex justify-between text-emerald-700">
                            <span>Tambahan Agen:</span>
                            <span className="font-bold text-blue-600">+ Rp {financialSummary.tambahanAgen.toLocaleString('id-ID')}</span>
                        </div>
                        <div className="flex justify-between text-emerald-700">
                            <span>Gaji Petugas (2 Orang):</span>
                            <span className="font-bold text-red-600">- Rp {financialSummary.gajiPetugasTotal.toLocaleString('id-ID')}</span>
                        </div>
                        <hr className="border-emerald-200" />
                        <div className="flex justify-between items-center bg-white border border-emerald-300 p-3 rounded-xl mt-2 shadow-sm">
                            <span className="text-xs font-black text-emerald-950 uppercase">Masuk Kas Listrik:</span>
                            <span className={`text-lg font-black ${financialSummary.masukKasMudaMudi >= 0 ? 'text-green-700' : 'text-red-600'}`}>
                                {financialSummary.masukKasMudaMudi >= 0 ? '+' : ''} Rp {financialSummary.masukKasMudaMudi.toLocaleString('id-ID')}
                            </span>
                        </div>
                    </div>
                </div>
            </div>

             {/* Modals */}
             <Modal 
                show={showOfficerModal} 
                onClose={() => {}} 
                title="Input Nama Petugas"
                footer={
                    <button 
                        onClick={() => {
                            if (officerInput.trim()) {
                                const currentList = billingData['--officers--'] || [];
                                const matchedOfficer = currentList.find(o => o.toLowerCase() === officerInput.trim().toLowerCase());
                                
                                if (matchedOfficer) {
                                    setOfficerName(matchedOfficer);
                                    setShowOfficerModal(false);
                                    setOfficerError(false);
                                } else {
                                    setOfficerError(true);
                                }
                            }
                        }} 
                        className="bg-blue-500 hover:bg-blue-700 text-white px-4 py-2 rounded-lg font-bold transition duration-300 disabled:bg-gray-300"
                        disabled={!officerInput.trim()}
                    >
                        Masuk
                    </button>
                }
            >
                <p className="mb-4 text-gray-600">Ketik nama petugas Anda untuk validasi pencatatan:</p>
                {(!billingData['--officers--'] || billingData['--officers--'].length === 0) ? (
                    <div className="text-center py-4">
                        <p className="text-red-500 mb-2 font-bold">Belum ada daftar petugas!</p>
                        <button onClick={() => {setShowOfficerModal(false); setShowOfficerManageModal(true);}} className="text-blue-500 underline text-sm">Klik di sini untuk menambahkan petugas pertama</button>
                    </div>
                ) : (
                    <div className="space-y-4">
                        <input 
                            type="text" 
                            value={officerInput} 
                            onChange={e => {setOfficerInput(e.target.value); setOfficerError(false);}} 
                            className={`w-full p-2 border rounded-md focus:ring-2 focus:ring-blue-500 outline-none ${officerError ? 'border-red-500' : 'border-gray-300'}`}
                            placeholder="Ketik Nama Anda..."
                            autoFocus
                        />
                        {officerError && (
                            <p className="text-red-500 text-xs mt-1">Nama petugas tidak terdaftar dalam sistem!</p>
                        )}
                    </div>
                )}
            </Modal>

            <Modal 
                show={showOfficerManageModal} 
                onClose={() => setShowOfficerManageModal(false)} 
                title="Kelola Daftar Petugas"
                footer={
                    <button onClick={() => setShowOfficerManageModal(false)} className="bg-gray-300 hover:bg-gray-400 text-gray-800 font-bold py-2 px-4 rounded transition duration-300">Tutup</button>
                }
            >
                <div className="mb-4">
                    <label className="block text-gray-700 text-sm font-bold mb-2">Tambah Petugas Baru:</label>
                    <div className="flex gap-2">
                        <input 
                            type="text" 
                            value={newOfficerName} 
                            onChange={e => setNewOfficerName(e.target.value)} 
                            className="flex-grow p-2 border rounded-md outline-none" 
                            placeholder="Nama Petugas..."
                        />
                        <button 
                            onClick={() => {
                                if (newOfficerName.trim()) {
                                    const currentList = billingData['--officers--'] || [];
                                    if (!currentList.includes(newOfficerName.trim())) {
                                        handleOfficersListChange([...currentList, newOfficerName.trim()]);
                                        setNewOfficerName('');
                                    } else {
                                        showToast("Nama sudah ada dalam daftar.", true);
                                    }
                                }
                            }} 
                            className="bg-blue-500 hover:bg-blue-600 text-white font-bold py-2 px-4 rounded transition duration-300"
                        >
                            Tambah
                        </button>
                    </div>
                </div>
                <div>
                    <label className="block text-gray-700 text-sm font-bold mb-2">Daftar Petugas Saat Ini:</label>
                    <div className="max-h-48 overflow-y-auto border rounded-md">
                        {(!billingData['--officers--'] || billingData['--officers--'].length === 0) ? (
                            <p className="p-4 text-gray-500 text-center italic text-sm">Belum ada petugas.</p>
                        ) : (
                            <ul className="divide-y">
                                {billingData['--officers--'].map(name => (
                                    <li key={name} className="flex justify-between items-center p-2 hover:bg-gray-50">
                                        <span className="text-sm font-medium">{name}</span>
                                        <button 
                                            onClick={() => {
                                                if (confirm(`Hapus ${name} dari daftar?`)) {
                                                    const newList = (billingData['--officers--'] || []).filter(o => o !== name);
                                                    handleOfficersListChange(newList);
                                                    if (officerName === name) setOfficerName('');
                                                }
                                            }} 
                                            className="text-red-500 hover:bg-red-50 p-1 rounded"
                                        >
                                            <svg xmlns="http://www.w3.org/2000/svg" width="16" height="16" fill="currentColor" viewBox="0 0 16 16"><path d="M5.5 5.5A.5.5 0 0 1 6 6v6a.5.5 0 0 1-1 0V6a.5.5 0 0 1 .5-.5zm2.5 0a.5.5 0 0 1 .5.5v6a.5.5 0 0 1-1 0V6a.5.5 0 0 1 .5-.5zm3 .5a.5.5 0 0 0-1 0v6a.5.5 0 0 0 1 0V6z"/><path fillRule="evenodd" d="M14.5 3a1 1 0 0 1-1 1H13v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V4h-.5a1 1 0 0 1-1-1V2a1 1 0 0 1 1-1H6a1 1 0 0 1 1-1h2a1 1 0 0 1 1 1h3.5a1 1 0 0 1 1 1v1zM4.118 4 4 4.059V13a1 1 0 0 0 1 1h6a1 1 0 0 0 1-1V4.059L11.882 4H4.118zM2.5 3V2h11v1h-11z"/></svg>
                                        </button>
                                    </li>
                                ))}
                            </ul>
                        )}
                    </div>
                </div>
            </Modal>

             <Modal show={showConfirmationModal} onClose={() => setShowConfirmationModal(false)} title="Konfirmasi Buka Kunci"
                footer={<>
                    <button onClick={() => setShowConfirmationModal(false)} className="bg-gray-300 hover:bg-gray-400 text-gray-800 font-bold py-2 px-4 rounded">Batal</button>
                    <button onClick={handleConfirmUnlock} className="bg-blue-500 hover:bg-blue-700 text-white font-bold py-2 px-4 rounded">OK</button>
                </>}>
                <p className="text-gray-600">Untuk membuka kunci, ketik "<strong className="text-blue-600">KONFIRMASI</strong>" di bawah ini.</p>
                <input type="text" value={confirmationInput} onChange={e => {setConfirmationInput(e.target.value); setConfirmationError(false);}} className={`w-full p-2 border rounded mt-2 ${confirmationError ? 'border-red-500' : 'border-gray-300'}`} />
                {confirmationError && <p className="text-red-500 text-sm mt-1">Input tidak sesuai.</p>}
            </Modal>
            
            <Modal show={showApiCodeModal} onClose={() => setShowApiCodeModal(false)} title={`Masukkan Kode Khusus (${apiVersion === 'v2' ? 'API v2 BetaBotz' : 'API v1'})`}
                footer={<>
                    <button onClick={() => setShowApiCodeModal(false)} className="bg-gray-300 hover:bg-gray-400 text-gray-800 font-bold py-2 px-4 rounded">Batal</button>
                    <button onClick={() => {
                        if (apiCodeInput === API_SECRET_CODE) {
                            setShowApiCodeModal(false);
                            setApiCodeError(false);
                            runApiFetch(CUSTOMERS, apiVersion);
                        } else {
                            setApiCodeError(true);
                        }
                    }} className="bg-blue-500 hover:bg-blue-700 text-white font-bold py-2 px-4 rounded">Lanjutkan</button>
                </>}>
                <p className="text-gray-600">Untuk mengambil data menggunakan <strong>{apiVersion === 'v2' ? 'API v2 (BetaBotz)' : 'API v1 (Lama)'}</strong>, silakan masukkan kode akses Anda.</p>
                <input type="password" value={apiCodeInput} onChange={e => {setApiCodeInput(e.target.value); setApiCodeError(false);}} className={`w-full p-2 border rounded mt-2 ${apiCodeError ? 'border-red-500' : 'border-gray-300'}`} />
                {apiCodeError && <p className="text-red-500 text-sm mt-1">Kode yang Anda masukkan salah.</p>}
            </Modal>

            <Modal show={showProgressModal} onClose={() => { if (!isFetchingApi) setShowProgressModal(false); }} title={`Mengambil Data (${apiVersion === 'v2' ? 'v2 BetaBotz' : 'v1'})...`}
                footer={<div className="flex flex-wrap justify-end gap-2 w-full">
                    {isFetchingApi && (
                        <button
                            onClick={handleStopApiFetch}
                            className="bg-red-600 hover:bg-red-700 text-white font-bold py-2 px-4 rounded"
                        >
                            Stop Proses
                        </button>
                    )}
                    {!isFetchingApi && isPausedApi && remainingCustomers.length > 0 && (
                        <button
                            onClick={() => runApiFetch(remainingCustomers, pausedApiVersion, true)}
                            className="bg-emerald-600 hover:bg-emerald-700 text-white font-bold py-2 px-4 rounded"
                        >
                            Lanjutkan ({remainingCustomers.length} tersisa)
                        </button>
                    )}
                    {!isFetchingApi && progress.failed.length > 0 && (
                        <button
                            onClick={() => runApiFetch(progress.failed, pausedApiVersion, false)}
                            className="bg-yellow-500 hover:bg-yellow-600 text-white font-bold py-2 px-4 rounded"
                        >
                            Coba Lagi Gagal ({progress.failed.length})
                        </button>
                    )}
                    <button
                        onClick={() => setShowProgressModal(false)}
                        disabled={isFetchingApi}
                        className="bg-gray-300 hover:bg-gray-400 text-gray-800 font-bold py-2 px-4 rounded disabled:opacity-50 disabled:cursor-not-allowed"
                    >
                        Tutup
                    </button>
                </div>}>
                <p className="text-center mb-2 text-sm font-medium">{progress.status}</p>
                <div className="w-full bg-gray-200 rounded-full h-4">
                    <div className="bg-blue-600 h-4 rounded-full transition-all duration-300" style={{ width: `${progress.percent}%` }}></div>
                </div>
                <textarea value={progress.log} rows={10} readOnly className="w-full mt-4 p-2 border rounded bg-gray-100 text-sm font-mono"></textarea>
            </Modal>

            {/* Modal My IP */}
            <Modal 
                show={showIpModal} 
                onClose={() => setShowIpModal(false)} 
                title="Informasi IP Address Perangkat"
                footer={<>
                    <button 
                        onClick={fetchMyIp} 
                        disabled={isIpLoading}
                        className="bg-gray-100 hover:bg-gray-200 text-gray-800 font-semibold py-2 px-4 rounded-lg flex items-center gap-1.5 text-sm"
                    >
                        <svg xmlns="http://www.w3.org/2000/svg" className={`h-4 w-4 ${isIpLoading ? 'animate-spin' : ''}`} fill="none" viewBox="0 0 24 24" stroke="currentColor">
                            <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15" />
                        </svg>
                        Segarkan
                    </button>
                    <button 
                        onClick={() => setShowIpModal(false)} 
                        className="bg-blue-600 hover:bg-blue-700 text-white font-bold py-2 px-4 rounded-lg text-sm"
                    >
                        Tutup
                    </button>
                </>}
            >
                <div className="space-y-4">
                    <p className="text-xs text-gray-600">
                        IP address ini digunakan untuk otorisasi dan <strong>whitelist</strong> pada API PLN BetaBotz agar data tagihan dapat ditarik dengan lancar.
                    </p>

                    {/* IP Perangkat (Browser / HP / Laptop) */}
                    <div className="p-3.5 bg-sky-50 border border-sky-200 rounded-xl">
                        <div className="flex justify-between items-center mb-1">
                            <span className="text-xs font-bold text-sky-800 flex items-center gap-1.5">
                                <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-sky-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M12 18h.01M8 21h8a2 2 0 002-2V5a2 2 0 00-2-2H8a2 2 0 00-2 2v14a2 2 0 002 2z" />
                                </svg>
                                IP Publik Perangkat Anda (Browser/HP):
                            </span>
                            <span className="text-[10px] bg-sky-200 text-sky-900 font-extrabold px-1.5 py-0.5 rounded">Klien</span>
                        </div>
                        <div className="flex items-center justify-between gap-2 mt-2">
                            <code className="text-sm font-mono font-bold text-gray-800 break-all select-all bg-white px-2.5 py-1.5 rounded-lg border border-sky-200 flex-1">
                                {deviceIp}
                            </code>
                            <button
                                onClick={() => handleCopyIp(deviceIp, 'device')}
                                className="bg-sky-600 hover:bg-sky-700 text-white text-xs font-bold py-2 px-3 rounded-lg transition-all flex items-center gap-1 shrink-0"
                            >
                                {copiedKey === 'device' ? (
                                    <>
                                        <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 20 20" fill="currentColor">
                                            <path fillRule="evenodd" d="M16.707 5.293a1 1 0 010 1.414l-8 8a1 1 0 01-1.414 0l-4-4a1 1 0 011.414-1.414L8 12.586l7.293-7.293a1 1 0 011.414 0z" clipRule="evenodd" />
                                        </svg>
                                        Disalin!
                                    </>
                                ) : (
                                    <>
                                        <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                            <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M8 5H6a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2v-1M8 5a2 2 0 002 2h2a2 2 0 002-2M8 5a2 2 0 012-2h2a2 2 0 012 2m0 0h2a2 2 0 012 2v3m2 4H10m0 0l3-3m-3 3l3 3" />
                                        </svg>
                                        Salin
                                    </>
                                )}
                            </button>
                        </div>
                    </div>

                    {/* IP Server / Proxy Backend */}
                    <div className="p-3.5 bg-emerald-50 border border-emerald-200 rounded-xl">
                        <div className="flex justify-between items-center mb-1">
                            <span className="text-xs font-bold text-emerald-800 flex items-center gap-1.5">
                                <svg xmlns="http://www.w3.org/2000/svg" className="h-4 w-4 text-emerald-600" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                    <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M5 12h14M5 12a2 2 0 01-2-2V6a2 2 0 012-2h14a2 2 0 012 2v4a2 2 0 01-2 2M5 12a2 2 0 00-2 2v4a2 2 0 002 2h14a2 2 0 002-2v-4a2 2 0 00-2-2m-2-4h.01M17 16h.01" />
                                </svg>
                                IP Server / Proxy (Request ke BetaBotz):
                            </span>
                            <span className="text-[10px] bg-emerald-200 text-emerald-900 font-extrabold px-1.5 py-0.5 rounded">Server</span>
                        </div>
                        <div className="flex items-center justify-between gap-2 mt-2">
                            <code className="text-sm font-mono font-bold text-gray-800 break-all select-all bg-white px-2.5 py-1.5 rounded-lg border border-emerald-200 flex-1">
                                {serverIp}
                            </code>
                            <button
                                onClick={() => handleCopyIp(serverIp, 'server')}
                                disabled={serverIp.includes('N/A') || serverIp.includes('Memuat') || serverIp.includes('Mendeteksi')}
                                className="bg-emerald-600 hover:bg-emerald-700 disabled:opacity-50 text-white text-xs font-bold py-2 px-3 rounded-lg transition-all flex items-center gap-1 shrink-0"
                            >
                                {copiedKey === 'server' ? (
                                    <>
                                        <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" viewBox="0 0 20 20" fill="currentColor">
                                            <path fillRule="evenodd" d="M16.707 5.293a1 1 0 010 1.414l-8 8a1 1 0 01-1.414 0l-4-4a1 1 0 011.414-1.414L8 12.586l7.293-7.293a1 1 0 011.414 0z" clipRule="evenodd" />
                                        </svg>
                                        Disalin!
                                    </>
                                ) : (
                                    <>
                                        <svg xmlns="http://www.w3.org/2000/svg" className="h-3.5 w-3.5" fill="none" viewBox="0 0 24 24" stroke="currentColor">
                                            <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={2} d="M8 5H6a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2v-1M8 5a2 2 0 002 2h2a2 2 0 002-2M8 5a2 2 0 012-2h2a2 2 0 012 2m0 0h2a2 2 0 012 2v3m2 4H10m0 0l3-3m-3 3l3 3" />
                                        </svg>
                                        Salin
                                    </>
                                )}
                            </button>
                        </div>
                    </div>

                    {/* Panduan Whitelist BetaBotz */}
                    <div className="bg-amber-50 border border-amber-200 rounded-xl p-3.5 text-xs text-amber-900">
                        <div className="font-bold flex items-center gap-1.5 mb-1.5 text-amber-800">
                            <span>📌 Cara Whitelist di Akun BetaBotz:</span>
                        </div>
                        <p className="mb-2 leading-relaxed">
                            Salin salah satu IP di atas, lalu tempelkan ke kolom <strong>Whitelist IP</strong> pada profil akun BetaBotz Anda.
                        </p>
                        <a
                            href="https://api.betabotz.eu.org/profile"
                            target="_blank"
                            rel="noopener noreferrer"
                            className="inline-flex items-center gap-1.5 text-xs font-bold text-white bg-amber-600 hover:bg-amber-700 py-1.5 px-3 rounded-lg shadow-sm transition duration-200"
                        >
                            Buka Profil BetaBotz ↗
                        </a>
                    </div>
                </div>
            </Modal>
            
            <footer className="text-center mt-8 text-gray-500 text-sm">
                <p>&copy; {new Date().getFullYear()} Dibuat oleh Ardan.</p>
            </footer>
        </div>
    );
};

// Main App Component
const App: React.FC = () => {
    const [user, setUser] = useState<User | null>(null);
    const [loading, setLoading] = useState(true);

    useEffect(() => {
        // Fallback timer agar layar tidak blank / macet pada spinner selamanya jika koneksi lambat
        const timer = setTimeout(() => {
            setLoading(false);
        }, 3000);

        const unsubscribe = auth.onAuthStateChanged((currentUser) => {
            clearTimeout(timer);
            setUser(currentUser);
            setLoading(false);
        });
        return () => {
            clearTimeout(timer);
            unsubscribe();
        };
    }, []);

    if (loading) {
        return <Spinner />;
    }

    return user ? <MainApp user={user} /> : <LoginPage />;
};

// Debounce utility
function debounce<F extends (...args: any[]) => any>(func: F, waitFor: number) {
  let timeout: ReturnType<typeof setTimeout> | null = null;

  return (...args: Parameters<F>): Promise<ReturnType<F>> =>
    new Promise(resolve => {
      if (timeout) {
        clearTimeout(timeout);
      }

      timeout = setTimeout(() => resolve(func(...args)), waitFor);
    });
}

// Function to generate report data, needed for export
const getReportData = (billingData: BillingData, month: string, year: string) => {
    return CUSTOMERS.map((customer, index) => {
        // FIX: Removed type cast and used optional chaining for cleaner, safer access.
        const data = billingData[customer.id]?.[month] || {};
        const bill = data.bill || 0;
        const total = parseInt(calculateAndFormatTotal(bill).replace(/\./g, ''))
        return {
            'No': index + 1,
            'ID Pelanggan': customer.id,
            'Nama Pelanggan': customer.name,
            'Tagihan Pokok (Rp)': bill,
            'Total (Rp)': total,
            'Status Pembayaran': data.paid ? 'Lunas' : 'Belum Lunas',
            'Catatan': data.notes || ''
        };
    });
};


export default App;