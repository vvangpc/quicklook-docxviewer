using System;
using System.Collections;
using System.Collections.Generic;

namespace QuickLook.Plugin.PatentDocxViewer
{
    // WPF uses IList for indexed access. An IEnumerable alone is copied into a
    // collection view, eagerly creating every entry before virtualization starts.
    internal sealed class ReviewEntries : IList
    {
        private readonly ReviewManuscript book;
        private readonly Dictionary<int, ReviewEntry> cache = new Dictionary<int, ReviewEntry>();

        internal ReviewEntries(ReviewManuscript book) { this.book = book; }

        public int Count { get { return book.Points.Count; } }
        internal int CachedCount { get { return cache.Count; } }

        internal ReviewEntry this[int index]
        {
            get
            {
                if (index < 0 || index >= Count) throw new ArgumentOutOfRangeException("index");
                ReviewEntry entry;
                if (!cache.TryGetValue(index, out entry))
                {
                    entry = new ReviewEntry(book, index);
                    cache.Add(index, entry);
                }
                return entry;
            }
        }

        // ScrollIntoView and selection repeatedly resolve an object back to its
        // index. A row belonging to an earlier filter must never match by index.
        public int IndexOf(object value)
        {
            var entry = value as ReviewEntry;
            ReviewEntry existing;
            return entry != null && cache.TryGetValue(entry.Index, out existing) && existing == entry ? entry.Index : -1;
        }

        public bool Contains(object value) { return IndexOf(value) >= 0; }

        public IEnumerator GetEnumerator()
        {
            for (int i = 0; i < Count; i++) yield return this[i];
        }

        public void CopyTo(Array array, int index)
        {
            if (array == null) throw new ArgumentNullException("array");
            if (index < 0) throw new ArgumentOutOfRangeException("index");
            if (array.Rank != 1 || array.Length - index < Count) throw new ArgumentException("array");
            for (int i = 0; i < Count; i++) array.SetValue(this[i], index + i);
        }

        object IList.this[int index]
        {
            get { return this[index]; }
            set { throw new NotSupportedException(); }
        }

        bool IList.IsReadOnly { get { return true; } }
        bool IList.IsFixedSize { get { return true; } }
        bool ICollection.IsSynchronized { get { return false; } }
        object ICollection.SyncRoot { get { return this; } }
        int IList.Add(object value) { throw new NotSupportedException(); }
        void IList.Insert(int index, object value) { throw new NotSupportedException(); }
        void IList.Remove(object value) { throw new NotSupportedException(); }
        void IList.RemoveAt(int index) { throw new NotSupportedException(); }
        void IList.Clear() { throw new NotSupportedException(); }
    }
}
