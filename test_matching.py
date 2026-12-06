import unittest
from update_catalogue import norm, forms, similarity, package, decide, num

class MatchTests(unittest.TestCase):
    def test_reordered_words(self):
        self.assertEqual(similarity(norm('Lettuce Green'),norm('Green Lettuce')),1)
    def test_alias(self):
        self.assertIn('palak',forms('Palak / Spinach - Natural'))
    def test_spelling(self):
        self.assertGreaterEqual(similarity(norm('Yellow Capsicun'),norm('Yellow Capsicum')),.90)
    def test_generic_words_not_enough(self):
        self.assertEqual(similarity(norm('Mint Leaves'),norm('Mango Leaves')),0)
    def test_pack_conversion(self):
        f={'Pack Size':.25,'Unit':'kg'}
        self.assertEqual(package(f,{'quantity':250,'unit':'gm','child_product_name':''}),'exact')
        self.assertEqual(package(f,{'quantity':500,'unit':'gm','child_product_name':''}),'mismatch')
    def test_piece_weight(self):
        self.assertEqual(package({'Pack Size':1,'Unit':'kg'}, {'quantity':1,'unit':'Piece','child_product_name':'950 - 1050 gm'}),'approximate weight per piece')
    def test_invalid_values(self):
        for x in (None,'','n/a',-1,float('inf'),True): self.assertIsNone(num(x))
        self.assertEqual(num('0'),0)
    def test_ambiguous_same_pack(self):
        f={'Product name':'Yellow Capsicum','Product Category':'Vegetables','Pack Size':.25,'Unit':'kg'}
        p={'parent_product_name':'Yellow Capsicum - Natural','quantity':250,'unit':'gm','child_product_name':'','Category':'Vegetables','Sub-category':'Salads','Status':'Enabled'}
        self.assertEqual(decide(f,[(2,p),(3,p.copy())])[0],'Manual review')
    def test_unmatched_wrong_pack(self):
        f={'Product name':'Rose Apple','Product Category':'Fruits','Pack Size':.25,'Unit':'kg'}
        p={'parent_product_name':'Rose Apple/Panneer - Natural','quantity':500,'unit':'gm','child_product_name':'','Category':'Fruits','Sub-category':'Fruits','Status':'Enabled'}
        self.assertEqual(decide(f,[(2,p)])[0],'Manual review')

if __name__=='__main__': unittest.main()
