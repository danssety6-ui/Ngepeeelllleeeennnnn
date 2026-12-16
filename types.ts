
export interface Customer {
  id: string;
  name: string;
  rt?: string;
}

export interface BillingRecord {
  bill?: number;
  paid?: boolean;
  notes?: string;
  officer?: string;
  // Fix: Add optional properties from LockStates to make it a supertype.
  billLocked?: boolean;
  monthFinalized?: boolean;
}

export interface LockStates {
  billLocked: boolean;
  monthFinalized: boolean;
}

// FIX: Redefined BillingData to correctly separate the lock states from customer billing records, resolving a type conflict.
export interface BillingData {
  '--locks--'?: {
    [month: string]: LockStates;
  };
  '--officers--'?: string[];
  [customerId: string]: any; 
}
