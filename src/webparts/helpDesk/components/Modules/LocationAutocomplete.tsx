import * as React from 'react';
import * as ReactDom from 'react-dom';

export interface ILocationAutocompleteProps {
  value: string;
  onChange: (value: string) => void;
  placeholder?: string;
  className?: string;
  style?: React.CSSProperties;
  countrycodes?: string;
  required?: boolean;
}

// Shared in-memory cache across all LocationAutocomplete instances for instant repeat lookups
const suggestionCache = new Map<string, string[]>();
const MAX_CACHE_ENTRIES = 150;

const setCacheEntry = (key: string, list: string[]): void => {
  if (suggestionCache.size >= MAX_CACHE_ENTRIES) {
    const oldestKey = suggestionCache.keys().next().value;
    if (oldestKey !== undefined) {
      suggestionCache.delete(oldestKey);
    }
  }
  suggestionCache.set(key, list);
};

export const LocationAutocomplete: React.FC<ILocationAutocompleteProps> = ({
  value,
  onChange,
  placeholder,
  className,
  style,
  countrycodes = '',
  required
}) => {
  const [query, setQuery] = React.useState<string>(value || '');
  const [suggestions, setSuggestions] = React.useState<string[]>([]);
  const [isOpen, setIsOpen] = React.useState<boolean>(false);
  const [highlightedIndex, setHighlightedIndex] = React.useState<number>(-1);
  const [dropdownPos, setDropdownPos] = React.useState<{
    top: number;
    left: number;
    width: number;
    openAbove: boolean;
  } | null>(null);

  const wrapperRef = React.useRef<HTMLDivElement>(null);
  const dropdownRef = React.useRef<HTMLDivElement>(null);
  const abortControllerRef = React.useRef<AbortController | null>(null);
  const skipNextSearchRef = React.useRef<boolean>(false);

  const updateDropdownPosition = React.useCallback((): void => {
    if (!wrapperRef.current || typeof window === 'undefined') return;
    const rect = wrapperRef.current.getBoundingClientRect();
    const spaceBelow = window.innerHeight - rect.bottom;
    const openAbove = spaceBelow < 230 && rect.top > spaceBelow;
    const minW = Math.max(rect.width, 260);
    const maxAllowedLeft = Math.max(8, window.innerWidth - minW - 8);
    const left = Math.max(8, Math.min(rect.left, maxAllowedLeft));
    setDropdownPos({
      top: openAbove ? rect.top - 4 : rect.bottom + 4,
      left,
      width: rect.width,
      openAbove
    });
  }, []);

  // Sync internal query if external value changes (e.g. form reset or prefill)
  React.useEffect(() => {
    setQuery(value || '');
  }, [value]);

  // Keep portaled suggestion list aligned on scroll / resize
  React.useEffect(() => {
    if (!isOpen || suggestions.length === 0) return;
    updateDropdownPosition();
    window.addEventListener('scroll', updateDropdownPosition, true);
    window.addEventListener('resize', updateDropdownPosition);
    return () => {
      window.removeEventListener('scroll', updateDropdownPosition, true);
      window.removeEventListener('resize', updateDropdownPosition);
    };
  }, [isOpen, suggestions.length, updateDropdownPosition]);

  // Click outside listener to dismiss suggestions
  React.useEffect(() => {
    const handleClickOutside = (event: MouseEvent): void => {
      const target = event.target as Node;
      const inWrapper = wrapperRef.current && wrapperRef.current.contains(target);
      const inDropdown = dropdownRef.current && dropdownRef.current.contains(target);
      if (!inWrapper && !inDropdown) {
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

  // Format Photon (GeoJSON) feature to "City/Town, State[, Country]"
  const formatPhotonFeature = (feature: any): string => {
    const props = (feature && feature.properties) || {};
    const city = props.name || props.city || props.town || props.village || props.county;
    const state = props.state;
    const country = props.country;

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
    return '';
  };

  // Fast cached + low-latency search effect (120ms debounce, Photon primary with Nominatim fallback)
  React.useEffect(() => {
    if (skipNextSearchRef.current) {
      skipNextSearchRef.current = false;
      return;
    }

    const trimmed = query.trim();
    if (trimmed.length < 2) {
      setSuggestions([]);
      setIsOpen(false);
      return;
    }

    const normalizedCountry = (countrycodes || '').trim().toLowerCase();
    const cacheKey = `${normalizedCountry}::${trimmed.toLowerCase()}`;
    const cached = suggestionCache.get(cacheKey);
    if (cached) {
      setSuggestions(cached);
      setIsOpen(cached.length > 0);
      return;
    }

    const timer = setTimeout(async () => {
      if (abortControllerRef.current) {
        abortControllerRef.current.abort();
      }
      const controller = new AbortController();
      abortControllerRef.current = controller;

      const allowedCodes = normalizedCountry
        ? normalizedCountry.split(',').map(c => c.trim()).filter(Boolean)
        : [];

      const dedupe = (labels: string[]): string[] => {
        const list: string[] = [];
        const seen = new Set<string>();
        for (let i = 0; i < labels.length; i++) {
          const label = labels[i];
          const k = label.toLowerCase();
          if (label && !seen.has(k)) {
            seen.add(k);
            list.push(label);
            if (list.length >= 5) break;
          }
        }
        return list;
      };

      // 1. Primary: Photon (fast typeahead built for OSM autocomplete)
      try {
        const photonLimit = allowedCodes.length > 0 ? 12 : 6;
        const photonUrl = `https://photon.komoot.io/api/?q=${encodeURIComponent(
          trimmed
        )}&lang=en&limit=${photonLimit}`;
        const photonRes = await fetch(photonUrl, {
          signal: controller.signal,
          headers: { Accept: 'application/json' }
        });

        if (photonRes.ok) {
          const photonData = await photonRes.json();
          const features: any[] = Array.isArray(photonData?.features) ? photonData.features : [];
          const filtered = allowedCodes.length > 0
            ? features.filter(f => {
                const cc = String(f?.properties?.countrycode || '').toLowerCase();
                return allowedCodes.indexOf(cc) !== -1;
              })
            : features;
          const list = dedupe(filtered.map(formatPhotonFeature));
          if (list.length > 0) {
            setCacheEntry(cacheKey, list);
            setSuggestions(list);
            setIsOpen(true);
            return;
          }
        }
      } catch {
        if (controller.signal.aborted) return;
        // Fall through to Nominatim fallback
      }

      // 2. Fallback: OpenStreetMap Nominatim
      try {
        const countryParam = normalizedCountry
          ? `&countrycodes=${encodeURIComponent(normalizedCountry)}`
          : '';
        const url = `https://nominatim.openstreetmap.org/search?q=${encodeURIComponent(
          trimmed
        )}&format=json&addressdetails=1&limit=5${countryParam}`;

        const res = await fetch(url, {
          signal: controller.signal,
          headers: { Accept: 'application/json' }
        });

        if (!res.ok) {
          setSuggestions([]);
          return;
        }

        const data = await res.json();
        if (Array.isArray(data) && data.length > 0) {
          const list = dedupe(data.map(formatPlace));
          setCacheEntry(cacheKey, list);
          setSuggestions(list);
          setIsOpen(list.length > 0);
        } else {
          setCacheEntry(cacheKey, []);
          setSuggestions([]);
          setIsOpen(false);
        }
      } catch {
        // Quietly ignore network failures / aborts
        if (!controller.signal.aborted) {
          setSuggestions([]);
        }
      }
    }, 120);

    return () => {
      clearTimeout(timer);
    };
  }, [query, countrycodes]);

  const handleSelect = (itemText: string): void => {
    skipNextSearchRef.current = true;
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

      {isOpen && suggestions.length > 0 && (() => {
        const dropdownEl = (
          <div
            ref={dropdownRef}
            style={{
              position: dropdownPos ? 'fixed' : 'absolute',
              top: dropdownPos ? `${dropdownPos.top}px` : 'calc(100% + 4px)',
              left: dropdownPos ? `${dropdownPos.left}px` : 0,
              transform: dropdownPos && dropdownPos.openAbove ? 'translateY(-100%)' : undefined,
              minWidth: dropdownPos ? `${dropdownPos.width}px` : '100%',
              width: 'max-content',
              maxWidth: 'min(380px, calc(100vw - 16px))',
              zIndex: 10050,
              backgroundColor: '#ffffff',
              borderRadius: '6px',
              border: '1px solid #cbd5e1',
              boxShadow: '0 8px 16px -2px rgba(15, 23, 42, 0.14), 0 2px 4px -1px rgba(15, 23, 42, 0.08)',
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
                  <span style={{ flex: 1, whiteSpace: 'normal', wordBreak: 'break-word' }}>
                    {item}
                  </span>
                </div>
              );
            })}
          </div>
        );

        if (typeof document !== 'undefined' && document.body && dropdownPos) {
          return ReactDom.createPortal(dropdownEl, document.body);
        }
        return dropdownEl;
      })()}
    </div>
  );
};

