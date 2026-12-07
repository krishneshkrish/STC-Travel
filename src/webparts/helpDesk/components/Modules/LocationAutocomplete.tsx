import * as React from 'react';

export interface ILocationAutocompleteProps {
  value: string;
  onChange: (value: string) => void;
  placeholder?: string;
  className?: string;
  style?: React.CSSProperties;
  countrycodes?: string;
  required?: boolean;
}

export const LocationAutocomplete: React.FC<ILocationAutocompleteProps> = ({
  value,
  onChange,
  placeholder,
  className,
  style,
  countrycodes = 'in',
  required
}) => {
  const [query, setQuery] = React.useState<string>(value || '');
  const [suggestions, setSuggestions] = React.useState<string[]>([]);
  const [isOpen, setIsOpen] = React.useState<boolean>(false);
  const [highlightedIndex, setHighlightedIndex] = React.useState<number>(-1);

  const wrapperRef = React.useRef<HTMLDivElement>(null);
  const abortControllerRef = React.useRef<AbortController | null>(null);

  // Sync internal query if external value changes (e.g. form reset or prefill)
  React.useEffect(() => {
    setQuery(value || '');
  }, [value]);

  // Click outside listener to dismiss suggestions
  React.useEffect(() => {
    const handleClickOutside = (event: MouseEvent): void => {
      if (wrapperRef.current && !wrapperRef.current.contains(event.target as Node)) {
        setIsOpen(false);
        setHighlightedIndex(-1);
      }
    };
    document.addEventListener('mousedown', handleClickOutside);
    return () => {
      document.removeEventListener('mousedown', handleClickOutside);
    };
  }, []);

  // Format Nominatim API item to "City/Town, State"
  const formatPlace = (item: any): string => {
    const addr = item.address || {};
    const city =
      addr.city ||
      addr.town ||
      addr.village ||
      addr.suburb ||
      addr.municipality ||
      addr.state_district ||
      addr.county ||
      item.name;
    const state = addr.state;
    const country = addr.country;

    if (city && state && city.toLowerCase() !== state.toLowerCase()) {
      if (country && country.toLowerCase() !== 'india') {
        return `${city}, ${state}, ${country}`;
      }
      return `${city}, ${state}`;
    }
    if (city) {
      if (country && country.toLowerCase() !== 'india') {
        return `${city}, ${country}`;
      }
      return city;
    }
    const parts = (item.display_name || '').split(',').map((p: string) => p.trim()).filter(Boolean);
    if (parts.length >= 2) {
      return `${parts[0]}, ${parts[1]}`;
    }
    return parts[0] || item.display_name || '';
  };

  // Debounced search effect (300ms)
  React.useEffect(() => {
    const trimmed = query.trim();
    if (trimmed.length < 2) {
      setSuggestions([]);
      setIsOpen(false);
      return;
    }

    const timer = setTimeout(async () => {
      if (abortControllerRef.current) {
        abortControllerRef.current.abort();
      }
      const controller = new AbortController();
      abortControllerRef.current = controller;

      try {
        const countryParam = countrycodes ? `&countrycodes=${encodeURIComponent(countrycodes)}` : '';
        const url = `https://nominatim.openstreetmap.org/search?q=${encodeURIComponent(
          trimmed
        )}&format=json&addressdetails=1&limit=5${countryParam}`;

        const res = await fetch(url, {
          signal: controller.signal,
          headers: {
            Accept: 'application/json'
          }
        });

        if (!res.ok) {
          setSuggestions([]);
          return;
        }

        const data = await res.json();
        if (Array.isArray(data) && data.length > 0) {
          const list: string[] = [];
          const seen = new Set<string>();

          data.forEach(item => {
            const label = formatPlace(item);
            if (label && !seen.has(label.toLowerCase())) {
              seen.add(label.toLowerCase());
              list.push(label);
            }
          });

          setSuggestions(list);
          setIsOpen(list.length > 0);
        } else {
          setSuggestions([]);
          setIsOpen(false);
        }
      } catch {
        // Quietly ignore network failures / aborts
        setSuggestions([]);
      }
    }, 300);

    return () => {
      clearTimeout(timer);
    };
  }, [query, countrycodes]);

  const handleSelect = (itemText: string): void => {
    setQuery(itemText);
    onChange(itemText);
    setIsOpen(false);
    setHighlightedIndex(-1);
  };

  const handleInputChange = (e: React.ChangeEvent<HTMLInputElement>): void => {
    const val = e.target.value;
    setQuery(val);
    onChange(val);
    setHighlightedIndex(-1);
    if (!isOpen && val.trim().length >= 2) {
      setIsOpen(true);
    }
  };

  const handleKeyDown = (e: React.KeyboardEvent<HTMLInputElement>): void => {
    if (!isOpen || suggestions.length === 0) {
      if (e.key === 'ArrowDown' && suggestions.length > 0) {
        setIsOpen(true);
        setHighlightedIndex(0);
        e.preventDefault();
      }
      return;
    }

    if (e.key === 'ArrowDown') {
      e.preventDefault();
      setHighlightedIndex(prev => (prev < suggestions.length - 1 ? prev + 1 : 0));
    } else if (e.key === 'ArrowUp') {
      e.preventDefault();
      setHighlightedIndex(prev => (prev > 0 ? prev - 1 : suggestions.length - 1));
    } else if (e.key === 'Enter') {
      if (highlightedIndex >= 0 && highlightedIndex < suggestions.length) {
        e.preventDefault();
        handleSelect(suggestions[highlightedIndex]);
      }
    } else if (e.key === 'Escape') {
      e.preventDefault();
      setIsOpen(false);
      setHighlightedIndex(-1);
    }
  };

  return (
    <div ref={wrapperRef} style={{ position: 'relative', width: '100%' }}>
      <input
        type="text"
        placeholder={placeholder}
        value={query}
        onChange={handleInputChange}
        onKeyDown={handleKeyDown}
        onFocus={() => {
          if (suggestions.length > 0 && query.trim().length >= 2) {
            setIsOpen(true);
          }
        }}
        className={className}
        style={style}
        required={required}
        autoComplete="off"
      />

      {isOpen && suggestions.length > 0 && (
        <div
          style={{
            position: 'absolute',
            top: 'calc(100% + 4px)',
            left: 0,
            right: 0,
            zIndex: 1050,
            backgroundColor: '#ffffff',
            borderRadius: '6px',
            border: '1px solid #cbd5e1',
            boxShadow: '0 8px 16px -2px rgba(15, 23, 42, 0.12), 0 2px 4px -1px rgba(15, 23, 42, 0.06)',
            maxHeight: '220px',
            overflowY: 'auto',
            padding: '4px 0'
          }}
        >
          {suggestions.map((item, index) => {
            const isHighlighted = index === highlightedIndex;
            return (
              <div
                key={`${item}-${index}`}
                onMouseDown={e => {
                  e.preventDefault();
                  handleSelect(item);
                }}
                onMouseEnter={() => setHighlightedIndex(index)}
                style={{
                  padding: '8px 14px',
                  fontSize: '12.5px',
                  cursor: 'pointer',
                  backgroundColor: isHighlighted ? '#f1f5f9' : '#ffffff',
                  color: isHighlighted ? '#0284c7' : '#1e293b',
                  fontWeight: isHighlighted ? 600 : 400,
                  display: 'flex',
                  alignItems: 'center',
                  gap: '8px',
                  transition: 'background-color 0.1s ease'
                }}
              >
                <span style={{ fontSize: '13px', opacity: 0.65 }}>📍</span>
                <span style={{ flex: 1, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                  {item}
                </span>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
};

