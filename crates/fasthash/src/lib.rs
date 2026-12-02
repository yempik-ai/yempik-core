//! Fast, non-cryptographic hashing for message deduplication.
//!
//! Provider adapters receive the same message more than once (webhook retries,
//! overlapping sync windows). We hash a canonical projection of each message
//! and drop duplicates before they reach the draft pipeline.
//!
//! This crate is deliberately dependency-free: it is compiled to a native
//! module for the ingest workers and to WASM for the edge functions, and the
//! two builds must produce byte-identical digests. Do not swap the hash for a
//! seeded one (`ahash`, `RandomState`) or the digests stop being comparable.

const FNV_OFFSET: u64 = 0xcbf2_9ce4_8422_2325;
const FNV_PRIME: u64 = 0x0000_0100_0000_01b3;

/// FNV-1a over raw bytes. Stable across platforms and releases.
pub fn fnv1a(bytes: &[u8]) -> u64 {
    let mut hash = FNV_OFFSET;
    for byte in bytes {
        hash ^= u64::from(*byte);
        hash = hash.wrapping_mul(FNV_PRIME);
    }
    hash
}

/// The fields that identify a message across providers.
#[derive(Debug, Clone, PartialEq, Eq)]
pub struct MessageKey<'a> {
    pub mailbox: &'a str,
    pub provider_id: &'a str,
    pub thread_id: Option<&'a str>,
    pub received_at_unix: i64,
}

impl MessageKey<'_> {
    /// Hashes the canonical projection: fields joined by a unit separator,
    /// so `("ab", "c")` and `("a", "bc")` never collide by construction.
    pub fn digest(&self) -> u64 {
        let mut buf = Vec::with_capacity(
            self.mailbox.len() + self.provider_id.len() + self.thread_id.map_or(0, str::len) + 24,
        );
        buf.extend_from_slice(self.mailbox.as_bytes());
        buf.push(0x1f);
        buf.extend_from_slice(self.provider_id.as_bytes());
        buf.push(0x1f);
        if let Some(thread) = self.thread_id {
            buf.extend_from_slice(thread.as_bytes());
        }
        buf.push(0x1f);
        buf.extend_from_slice(&self.received_at_unix.to_le_bytes());
        fnv1a(&buf)
    }
}

/// A bounded set of recently seen digests. Oldest entries are evicted first.
pub struct SeenSet {
    capacity: usize,
    order: std::collections::VecDeque<u64>,
    members: std::collections::HashSet<u64>,
}

impl SeenSet {
    pub fn with_capacity(capacity: usize) -> Self {
        assert!(capacity > 0, "capacity must be positive");
        Self {
            capacity,
            order: std::collections::VecDeque::with_capacity(capacity),
            members: std::collections::HashSet::with_capacity(capacity),
        }
    }

    /// Returns `true` the first time a digest is seen, `false` for duplicates.
    pub fn insert(&mut self, digest: u64) -> bool {
        if !self.members.insert(digest) {
            return false;
        }
        if self.order.len() == self.capacity {
            if let Some(oldest) = self.order.pop_front() {
                self.members.remove(&oldest);
            }
        }
        self.order.push_back(digest);
        true
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn fnv1a_matches_reference_vectors() {
        assert_eq!(fnv1a(b""), 0xcbf2_9ce4_8422_2325);
        assert_eq!(fnv1a(b"a"), 0xaf63_dc4c_8601_ec8c);
    }

    #[test]
    fn separator_prevents_field_shift_collisions() {
        let a = MessageKey { mailbox: "ab", provider_id: "c", thread_id: None, received_at_unix: 0 };
        let b = MessageKey { mailbox: "a", provider_id: "bc", thread_id: None, received_at_unix: 0 };
        assert_ne!(a.digest(), b.digest());
    }

    #[test]
    fn seen_set_drops_duplicates_and_evicts_oldest() {
        let mut seen = SeenSet::with_capacity(2);
        assert!(seen.insert(1));
        assert!(!seen.insert(1));
        assert!(seen.insert(2));
        assert!(seen.insert(3));
        assert!(seen.insert(1));
    }
}
