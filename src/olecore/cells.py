from collections import defaultdict
def group_by_cell(objects):
    out=defaultdict(list)
    for obj in objects:
        if obj.cell_address is not None: out[obj.cell_address].append(obj)
    return dict(out)
def objects_at(objects,sheet_name,row,column):
    return group_by_cell(objects).get((sheet_name,row,column),[])
