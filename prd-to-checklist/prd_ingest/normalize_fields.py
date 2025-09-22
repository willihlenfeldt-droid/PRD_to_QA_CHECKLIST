#!/usr/bin/env python3
"""
Field Normalizer Module
----------------------
Normalizes and validates fields from PRD data for checklist generation.
"""

from datetime import datetime
from typing import Dict, Any, Optional
import re

class FieldNormalizer:
    def __init__(self):
        self.date_format = '%Y-%m-%d'
        
    def normalize_date(self, date_str: str) -> Optional[str]:
        """Normalize date to YYYY-MM-DD format"""
        if not date_str:
            return None
            
        try:
            # Try parsing with datetime
            dt = datetime.strptime(date_str, self.date_format)
            return dt.strftime(self.date_format)
        except ValueError:
            return None
            
    def normalize_currency(self, amount: str) -> Optional[float]:
        """Convert currency strings to float values"""
        if not amount:
            return None
            
        # Remove currency symbols and whitespace
        amount = re.sub(r'[^\d.-]', '', str(amount))
        try:
            return float(amount)
        except ValueError:
            return None
            
    def normalize_behavior_code(self, code: str) -> str:
        """Normalize behavior code format"""
        if not code:
            return ''
        # Remove special characters and whitespace
        return re.sub(r'[^\w-]', '', str(code)).upper()
        
    def normalize_reward_type(self, reward_type: str) -> str:
        """Normalize reward type to standard values"""
        if not reward_type:
            return ''
            
        reward_type = reward_type.lower().strip()
        
        # Map common variations to standard values
        reward_map = {
            'healthy_reward_dollars': ['healthy reward', 'reward dollars', 'hr dollars'],
            'gift_card': ['gift card', 'giftcard', 'card'],
            'merchandise': ['merch', 'goods', 'items'],
            'digital_gift': ['digital', 'e-gift', 'virtual']
        }
        
        for standard, variations in reward_map.items():
            if any(var in reward_type for var in variations):
                return standard
                
        return reward_type
        
    def normalize_member_eligibility(self, eligibility: str) -> Dict[str, Any]:
        """Parse and normalize member eligibility criteria"""
        if not eligibility:
            return {}
            
        criteria = {}
        
        # Extract age requirements
        age_match = re.search(r'(\d+)\+', eligibility)
        if age_match:
            criteria['min_age'] = int(age_match.group(1))
            
        # Look for common eligibility flags
        criteria.update({
            'diabetes': bool(re.search(r'diabetes.*=\s*y', eligibility, re.I)),
            'pregnant': bool(re.search(r'pr?eg.*=\s*y', eligibility, re.I)),
            'postpartum': bool(re.search(r'post.*delivery.*=\s*y', eligibility, re.I))
        })
        
        return criteria
        
    def normalize_activity_data(self, activity_data: Dict[str, Any]) -> Dict[str, Any]:
        """Normalize all fields in an activity record"""
        normalized = {}
        
        # Apply appropriate normalization to each field
        for key, value in activity_data.items():
            if key in ['start_date', 'end_date']:
                normalized[key] = self.normalize_date(value)
            elif key in ['incentive_amount', 'incentive_cap']:
                normalized[key] = self.normalize_currency(value)
            elif key == 'behavior_code':
                normalized[key] = self.normalize_behavior_code(value)
            elif key == 'reward_type':
                normalized[key] = self.normalize_reward_type(value)
            elif key == 'eligible_member_identifiers':
                normalized[key] = self.normalize_member_eligibility(value)
            else:
                # For other fields, just ensure they're strings and clean whitespace
                normalized[key] = str(value).strip() if value else ''
                
        return normalized