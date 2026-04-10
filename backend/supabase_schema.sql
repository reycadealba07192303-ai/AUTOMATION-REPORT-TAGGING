-- Supabase PostgreSQL Schema for Excel Report Tagging Automation

-- Table to store raw incoming Daily Remark records (useful for logging and initial data processing)
CREATE TABLE public.raw_daily_remarks (
    id UUID DEFAULT extensions.uuid_generate_v4() PRIMARY KEY,
    upload_batch_id UUID, -- To group records from the same upload
    call_status TEXT,
    status TEXT,
    remark TEXT,
    remark_by TEXT,
    remark_type TEXT,
    agent_id TEXT,
    account_number TEXT,
    dialed_number TEXT,
    date TIMESTAMP WITH TIME ZONE,
    created_at TIMESTAMP WITH TIME ZONE DEFAULT timezone('utc'::text, now()) NOT NULL
);

-- Table defining the Final Result Tagging Template (The "Banks" / Final Output)
-- Based on the columns of `20260319_spm_and_associates_DAILYTAGGING.xlsx`
CREATE TABLE public.final_tagging_reports (
    id UUID DEFAULT extensions.uuid_generate_v4() PRIMARY KEY,
    upload_batch_id UUID,
    
    -- The specific final template schema requested
    contract_number TEXT,                 -- Header: Contract Number (contract_id)
    visit_result TEXT,                    -- Header: Visit Result (result)
    visited_address TEXT,                 -- Header: Visited Address (address_visited_type)
    visited_address_detail TEXT,          -- Header: Visited Address Detail (address_visited_detail)
    spoken_to TEXT,                       -- Header: Spoken To (rc3_relation)
    spoken_to_name TEXT,                  -- Header: Spoken To-Name (rc1_name)
    spoken_to_relationship TEXT,          -- Header: Spoken To-Relationship (rc1_relation)
    spoken_to_contact_phone TEXT,         -- Header: Spoken To-Contact Phone (rc1_phone)
    spoken_to_email TEXT,                 -- Header: Spoken To-E-mail (spoken_contact)
    ptp_date DATE,                        -- Header: PTP Date (ptp_date)
    ptp_amount NUMERIC(10, 2),            -- Header: Settlement / PTP Amount (ptp_amount)
    collector TEXT,                       -- Header: Collector (Matches Agent ID)
    visit_date DATE,                      -- Header: Visit_Date
    notes TEXT,                           -- Header: Notes (Remarks)
    new_found_number TEXT,                -- Header: New Found Number
    
    created_at TIMESTAMP WITH TIME ZONE DEFAULT timezone('utc'::text, now()) NOT NULL
);

-- Note: Excel duplicate filtering rules (e.g. Settlement Accepted over RTP) 
-- will be executed by the robust FastAPI pandas backend *before* inserting into final_tagging_reports 
-- to ensure maximum speed and exact correctness of the complex logic.
