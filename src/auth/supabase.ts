import { createClient } from '@supabase/supabase-js'

const supabaseUrl = 'https://lqaoqwznwisbrpkprvif.supabase.co'
const supabaseAnonKey = 'sb_publishable_nlrjuJfBsaiyzoFSNh2Tqw_EEm39ZXp'

export const supabase = createClient(supabaseUrl, supabaseAnonKey)