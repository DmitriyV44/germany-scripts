import main
import os
import shutil


def Main(listrow):
    for item in listrow:
        if os.path.exists(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0])):
            continue
        else:
            if 'table' in item[0]:
                if os.path.exists(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('table', 'tea'))):
                    shutil.copy(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('table', 'tea')), os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0]))
                elif os.path.exists(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('table', 'coffee'))):
                    shutil.copy(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('table', 'coffee')), os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0]))

            elif 'tea' in item[0]:
                if os.path.exists(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('tea', 'table'))):
                    shutil.copy(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('tea', 'table')), os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0]))
                elif os.path.exists(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('tea', 'coffee'))):
                    shutil.copy(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('tea', 'coffee')), os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0]))
            else:
                if os.path.exists(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('coffee', 'table'))):
                    shutil.copy(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('coffee', 'table')), os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0]))
                elif os.path.exists(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('coffee', 'tea'))):
                    shutil.copy(os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0].replace('coffee', 'tea')), os.path.join(r'D:\Dropbox\SHOP\!luxury-media-galerie\Dmitriy\title', item[0]))

