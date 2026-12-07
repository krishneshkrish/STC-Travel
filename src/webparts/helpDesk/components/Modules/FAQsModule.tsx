import * as React from 'react';
import styles from '../wireframe.module.scss';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { IUserInfo } from '../../services/AuthService';
import { UserRole } from '../../services/RoleHelper';
import { SPService, IFAQ } from '../../services/SPService';

export interface IFAQsModuleProps {
  context: WebPartContext;
  user: IUserInfo;
}

export const FAQsModule: React.FC<IFAQsModuleProps> = ({ context, user }) => {
  const [faqs, setFaqs] = React.useState<IFAQ[]>([]);
  const [isLoading, setIsLoading] = React.useState<boolean>(true);
  const [error, setError] = React.useState<string | null>(null);

  // Filters state
  const [searchQuery, setSearchQuery] = React.useState('');
  const [selectedCategory, setSelectedCategory] = React.useState('All');
  const [selectedVisibility, setSelectedVisibility] = React.useState('All');

  React.useEffect(() => {
    const loadFaqs = async (): Promise<void> => {
      setIsLoading(true);
      setError(null);
      try {
        const spService = new SPService(context);
        const data = await spService.getFAQs();
        setFaqs(data);
      } catch (e) {
        console.error("Failed to load FAQs", e);
        setError("Unable to load FAQs from SharePoint. Displaying mock data.");
      } finally {
        setIsLoading(false);
      }
    };
    loadFaqs().catch(console.error);
  }, [context]);

  // Roles checking
  const isAgentOrAdmin = user.role === UserRole.ServiceDeskAgent || user.role === UserRole.SuperAdmin;

  const filteredFaqs = React.useMemo(() => {
    return faqs.filter(faq => {
      // 1. Filter out Inactive/Draft articles
      const isActive = faq.Status === 'Active' || faq.Status === 'Published';
      if (!isActive) return false;

      // 2. Role-based access filtering (Private articles visible only to internal agents/admins)
      if (faq.Visibility === 'Private' && !isAgentOrAdmin) {
        return false;
      }

      // 3. Category Filter
      if (selectedCategory !== 'All' && faq.Category !== selectedCategory) {
        return false;
      }

      // 4. Visibility Filter (Agents & Admins can filter by visibility)
      if (isAgentOrAdmin && selectedVisibility !== 'All') {
        const targetVisibility = selectedVisibility === 'Public Only' ? 'Public' : 'Private';
        if (faq.Visibility !== targetVisibility) {
          return false;
        }
      }

      // 5. Search Query filter (matches Title or Answer)
      if (searchQuery.trim()) {
        const q = searchQuery.toLowerCase();
        const matchesTitle = faq.Title && faq.Title.toLowerCase().indexOf(q) !== -1;
        const matchesAnswer = faq.Answer && faq.Answer.toLowerCase().indexOf(q) !== -1;
        return matchesTitle || matchesAnswer;
      }

      return true;
    });
  }, [faqs, searchQuery, selectedCategory, selectedVisibility, isAgentOrAdmin]);

  // Extract unique categories for dropdown option lists
  const categories = React.useMemo(() => {
    const list: string[] = [];
    faqs.forEach(f => {
      if (f.Category && list.indexOf(f.Category) === -1) {
        list.push(f.Category);
      }
    });
    return list;
  }, [faqs]);

  return (
    <div>
      <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
        <h1 className={styles.pageHeader} style={{ margin: 0 }}>FAQs</h1>
        {isAgentOrAdmin && (
          <span style={{ fontSize: '13px', backgroundColor: '#e2e8f0', color: '#1e293b', padding: '6px 12px', borderRadius: '20px', fontWeight: 600 }}>
            Authorized View (Agent/Admin)
          </span>
        )}
      </div>

      {error && (
        <div style={{ padding: '12px', backgroundColor: '#fee2e2', border: '1.5px solid #ef4444', borderRadius: '8px', color: '#b91c1c', fontSize: '13px', marginBottom: '20px' }}>
          ⚠️ {error}
        </div>
      )}

      <div style={{ display: 'flex', gap: '10px', marginBottom: '20px', flexWrap: 'wrap' }}>
        <input 
          type="text" 
          className={styles.input} 
          placeholder="Search FAQs by keywords..." 
          value={searchQuery}
          onChange={(e) => setSearchQuery(e.target.value)}
          style={{ flex: 1, minWidth: '250px', marginBottom: 0 }} 
        />
        <select 
          className={styles.input} 
          value={selectedCategory}
          onChange={(e) => setSelectedCategory(e.target.value)}
          style={{ width: '200px', marginBottom: 0 }}
        >
          <option value="All">All Categories</option>
          <option value="Access">Access</option>
          <option value="Network">Network</option>
          <option value="Security">Security</option>
          {categories.map((cat: string) => (
            cat !== 'Access' && cat !== 'Network' && cat !== 'Security' && (
              <option key={cat} value={cat}>{cat}</option>
            )
          ))}
        </select>
        {isAgentOrAdmin && (
          <select 
            className={styles.input} 
            value={selectedVisibility}
            onChange={(e) => setSelectedVisibility(e.target.value)}
            style={{ width: '170px', marginBottom: 0 }}
          >
            <option value="All">Visibility: All</option>
            <option value="Public Only">Public Only</option>
            <option value="Private Only">Private (Agent Only)</option>
          </select>
        )}
      </div>

      {isLoading ? (
        <div style={{ textAlign: 'center', padding: '40px 0', color: '#64748b' }}>
          <div style={{ display: 'inline-block', width: '30px', height: '30px', border: '3px solid #e2e8f0', borderTopColor: '#2563eb', borderRadius: '50%', animation: 'spin 1s linear infinite' }} />
          <p style={{ marginTop: '12px', fontWeight: 500 }}>Loading FAQs...</p>
        </div>
      ) : filteredFaqs.length === 0 ? (
        <div style={{ textAlign: 'center', padding: '40px 0', border: '2px dashed #cbd5e1', borderRadius: '12px', backgroundColor: '#f8fafc' }}>
          <p style={{ color: '#64748b', fontSize: '15px', fontWeight: 500 }}>No FAQ articles matched your criteria.</p>
        </div>
      ) : (
        <div className={styles.grid} style={{ gridTemplateColumns: '1fr', gap: '16px' }}>
          {filteredFaqs.map(faq => (
            <div 
              key={faq.Id} 
              className={styles.card} 
              style={{ 
                alignItems: 'flex-start', 
                textAlign: 'left', 
                padding: '20px', 
                backgroundColor: '#ffffff',
                border: '2px solid #0f172a',
                borderRadius: '12px',
                boxShadow: '4px 4px 0px #0f172a',
                cursor: 'default'
              }}
            >
              <div style={{ display: 'flex', justifyContent: 'space-between', width: '100%', alignItems: 'center', gap: '12px' }}>
                <h3 style={{ margin: 0, color: '#0f172a', fontSize: '16px', fontWeight: 700 }}>{faq.Title}</h3>
                {user.role === UserRole.SuperAdmin && (
                  <span 
                    style={{ 
                      fontSize: '11px', 
                      padding: '3px 8px', 
                      backgroundColor: faq.Visibility === 'Public' ? '#dcfce7' : '#fee2e2', 
                      color: faq.Visibility === 'Public' ? '#15803d' : '#b91c1c', 
                      borderRadius: '10px',
                      fontWeight: 600,
                      textTransform: 'uppercase'
                    }}
                  >
                    {faq.Visibility}
                  </span>
                )}
              </div>
              <p style={{ color: '#334155', marginTop: '12px', fontSize: '14px', lineHeight: 1.5, whiteSpace: 'pre-wrap' }}>
                {faq.Answer}
              </p>
              <div style={{ fontSize: '12px', color: '#64748b', marginTop: '12px', display: 'flex', gap: '8px', alignItems: 'center', fontWeight: 500 }}>
                <span>Category:</span>
                <span style={{ backgroundColor: '#f1f5f9', padding: '2px 8px', borderRadius: '4px', color: '#334155' }}>
                  {faq.Category || 'General'}
                </span>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};
